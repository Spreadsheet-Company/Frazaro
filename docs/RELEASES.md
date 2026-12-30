# Releases

*Newest first. `tools/release.ps1 -Version X.Y.Z` publishes the section headed `## X.Y.Z` as that release's notes and refuses to run without one, so the notes are written before the release, never after. Cadence: a `0.5.N` patch at the end of each working day, a `0.N.0` minor at the end of each week; security and safety fixes ride the patches, larger features the minors. Each section carries a short *Known open security items* block: the standing advice, what closed in that release, and a pointer to the authoritative list. It does NOT re-enumerate every open item — that list lives in `docs/BETA_REARVIEW.md` (full, with dispositions) and `README.md` (plain words), which are edited once rather than copied into every release forever. Sections written before `0.5.3` keep their longer blocks as published; they are history, not a template.*

## 0.16.0

### What changed

- **A cell, a sheet and the sheet you work on can each be said more than
  one way.** `Work on Sheet1.` was refused, for want of the word `sheet`
  before the name, and so was `Put 23 into A1.`, for want of `cell`. Five
  freedoms now run through the phrasebook, 124 of the 254 sentence shapes
  it had, and 58 new shapes take the words a person tries first. Every
  sentence that worked before works as it did.
  - *A cell or a range without its word.* Where a sentence acts on a
    place, `cell` and `range` may be left out: `Put 23 into A1.`, `Make A1
    bold.`, `Clear A1:C10.`, `Sort A1:C50 by column B with header.`
  - *A cell read without its word.* `Put B2 into C3.`, `Set total to B2
    plus 1.`, `If B2 is empty, show "blank".` A word shaped like a cell is
    the cell wherever a sentence can take one, so `Set A1 to 5.` puts 5
    into A1. It follows that `Set q1 to 5.` writes into cell Q1: a figure
    kept under a name wants a name that is no cell, `q1-total`. After `sum
    of`, `average of`, `largest of`, `smallest of`, `median of` and
    `standard deviation of`, a range needs no word either: `Set total to
    the sum of B2:B10.`
  - *A tab, a worksheet.* Where a sentence says `sheet` it takes `tab` and
    `worksheet` too: `Delete tab Old.`, `Hide worksheet Workings.`, `Put 5
    into B2 of tab Data.`, `Set n to the number of tabs.`
  - *A sheet without its word.* `Hide Workings.`, `Rename Jan to
    January.`, `Move Jan after Dec.`, `Put 5 into B2 of Data.`, `Copy
    A1:C10 to Archive.` Four sentences keep the word, since the same words
    without it mean something else or could take away the wrong thing:
    `Delete sheet Old.`, `Copy sheet Jan.`, `Show sheet Notes.` and `Clear
    everything from sheet Scratch.` And after `Copy A1:C10 to`, a name in
    quotes is a range's name, so a sheet whose name needs its quotes keeps
    the word there: `Copy A1:C10 to sheet "Q1 Data".`
  - *The name before its word.* `Switch to the Data tab.`, `Hide the Notes
    sheet.`, `Delete the Old tab.` Said that way, `Work on`, `Switch to`
    and `Use` go to a sheet that is there and make none, so `Switch to the
    next sheet.` stops for want of a sheet called `next` and adds nothing.
  - *The sheet you work on.* `Work on Sheet1.`, `Work on tab Sheet1.` and
    `Work on sheet Sheet1.` mean the same, as do `Go to Data.` and `Go to
    sheet Data.` And a new sentence, `Switch to Sheet1.`, with `sheet`,
    `tab`, `worksheet` or none, means what `Work on` means: the sheet is
    made if the workbook has none of that name, and the run starts on it.
    `Go to` goes to a sheet that is already there, as before. `Use sheet
    Data.` means `Work on`, and `Select`, `Activate` and `Open` mean `Go
    to`: `Select sheet Data.`, `Open the Data tab.`
  - *More verbs for the same acts.* `Write 5 in B2.`, `Enter "Total" into
    A1.`, `Type 5 into B2.`; `Set B2 to 5.`, `Set the formula of B2 to
    "=A2*2".`, `Let total be 5.`; `Bold A1.`, `Italicize A1:C1.`, `Color A1
    yellow.`, `Highlight A1:C1 yellow.`, `Fill A1 with yellow.`; `Erase
    A1:C10.`; `Remove row 3.`, `Insert a row above row 3.`, `Add a row at
    row 3.`; `Autofit columns A:C.`, `Autofit all columns.`, `Resize column
    A to fit.`, `Make column A 20 wide.`, `Freeze the header row.`;
    `Duplicate sheet Jan.`, `Remove sheet Old.`, `Create a new sheet called
    Report.`; `Save the workbook.`
  - *What keeps its word.* One pair: `Copy cell A1 to cell C1.` copies the
    value, and `Copy A1 to C1.` copies as Excel's Copy does, formulas and
    formats with it. A range read for its values anywhere but after those
    six figures: `Remember range B2:B9 as figures.` And a name is still
    never shaped like a cell. `Add 5 to B2.` and `Increase B2 by 10.`
    change a name, so they are refused with the advice they always gave;
    for a cell, write `Set B2 to B2 plus 10.`
  - *Naming a sheet* is as it was: one word, or a name in quotes, and a
    name of two words always in quotes, `Work on "Q1 Data".` Any one word
    after `Work on` is a sheet's name, so `Work on A1.` works on a sheet
    called `a1`. One word is never a sheet's name unless it is quoted:
    `this`. `Work on this sheet.` is refused, a program being on its sheet
    already, where `Go to sheet this.` used to look for a sheet called
    `this`.
  - *A sheet that is not there.* `Go to sheet Nowhere.` used to stop a run
    in VBA's own words, "Subscript out of range". It stops in Frazaro's
    now: there is no sheet called "nowhere" in this workbook. And where
    the workbook has a sheet whose name is that name and more words, the
    stop names it and says how to write it. `Go to the Balance Sheet.`
    looks for a sheet called `balance`; in a workbook with a tab named
    *Balance Sheet*, the run stops saying that there is one called
    "Balance Sheet" and that a name of more than one word goes in quotes:
    `Go to "Balance Sheet".` `Hide`, `Rename`, `Move`, `Copy sheet` and
    the other sheet sentences say the same, and so do the three that
    write to a sheet they name: `Put 5 into B2 of Nowhere.`, `Copy A1:C10
    to Nowhere.` and `Set tab-color of Nowhere to "red".` Inside a
    `Try:`, those words are `the problem`. A program compiled before this
    release keeps the old stop until it is compiled again.
  - *Where a run starts.* A run starts on the sheet its program works on,
    and makes no `Output` sheet beside it. That is now read from what the
    sentence means and no longer from the English words `Work on sheet`,
    so it holds for each wording above, for a `Work on` inside a one-line
    `If`, and in the Spanish edition, whose `Trabaja en la hoja Results.`
    used to start on an `Output` sheet it had made. *Validate
    Instructions* refuses each wording aimed at one of Frazaro's own
    sheets, and *Undo Last Run* reaches the sheets they name. A program
    that never says which sheet it works on starts on an `Output` sheet,
    as before. `Go to Data.` does not say it, and neither does the name
    before its word, `Work on the Data sheet.`: each goes to a sheet that
    is there.
  - *If you keep a phrasebook of your own* that already teaches one of
    these wordings, say a rule `work on {s:sheet}`, it is refused when it
    loads, as a duplicate of the built-in sentence that now reads the same
    words. Delete your rule. Written as an override, as the refusal
    offers, yours replaces the built-in sentence whole, and `Work on sheet
    Sheet1.` is then refused. The same holds for a rule of yours that
    teaches one of the new sentences, say `select sheet {s:sheet}`: the
    refusal names the built-in sentence it duplicates. A rule that only
    begins with one of the new verbs, `write {e:expr} to log`, loads as
    before.
  - *Not yet:* a sheet's name of two words without quotes, `Work on Q1
    Data.`; arithmetic said to a cell, `Add 5 to B2.`; and `Delete cell
    B2.`, since Excel's Delete moves the cells beside it: say `Clear B2.`
    or `Delete B2 and shift cells up.` And a sheet that is not there
    still stops a run in VBA's words where a sentence reads a cell of it
    or protects it: `Set x to cell B2 of sheet Nowhere.`, `Protect sheet
    Nowhere with password "p".` (G-PARAPHRASE).
- **Under *Interpret and Run*, a sentence can write a cell of a sheet it
  names.** `Put 5 into cell B2 of sheet Data.`, and its other wordings,
  `Put 5 into B2 of Data.`, ran under *Compile and Run* and were refused
  under *Interpret and Run*, in words about how the Interpreter is
  built. They write the cell now, on the sheet named, and the run stays
  on the sheet it was on. The value is written as a value, as every
  value is under *Interpret and Run*: a text that begins with `=` stays
  the text it is. And where a step asks Excel for something outside the
  fixed list of Excel's features that the Interpreter runs, the stop now
  says so in plain words, names what the step asked for, and names
  *Compile and Run*, which is not held to that list. (`IN.16`.)
- **A cell on another sheet can be read without the word `cell`.** `Put
  Summary!B9 into cell A1.` and `If Summary!B9 equals GL!C4, show
  "tied".` read the cell on that sheet, as `cell Summary!B9` always
  did. Before, `Summary!B9` without the word was a place to write to and
  could not be read, so such a sentence did not run.
- **A row that says `must` or `should` is a control: a run checks it and
  tells you whether it holds.** `Cell B9 must equal cell C4.`, `Summary!B9
  must equal GL!C4.`, `Cell D2 should not be empty.`, `Cell B9 should be at
  most 2000.`, and, of a range or a column, `Column G should not contain
  "Unpaid".` and `Range A1:D50 must contain "Total".` A control takes each
  comparison an `If` takes. It changes nothing: a run checks every control
  on its way and stops at none, and when it has finished, column C says
  each control's result beside its sentence. `Holds.` is green. A `must`
  that does not hold is red and a `should` yellow, each with what was
  found: `Does not hold: 1240 against 1250.`, `Does not hold: it is
  empty.`, `Does not hold: found in row 14.` One message at the end lists
  the controls that need a look, the `must` rows first, and says that the
  run counts as failed when a `must` is among them.
  - *Before a run*, *Validate Instructions* marks a control `Not run
    yet.`, where it marks an instruction `OK`: only a run can say that a
    control holds.
  - *A cell that shows an error*, `#N/A` or `#DIV/0!`, cannot be compared.
    The control's row says so, `Could not be checked: the value before
    'must' is an error value, #N/A.`, in red for a `must` and yellow for a
    `should`, and the run goes on.
  - *Two numbers are compared as a formula in a cell compares them.* They
    are equal where they are equal to fifteen significant digits, which is
    the precision Excel keeps. A cell that holds `=0.1+0.2` equals 0.3 to a
    control, as it does to `=A1=A2` in a cell. A number that stands exactly
    half way between two numbers of fifteen digits counts as the one
    further from 0, as Excel counts it. (`AXM.14`.)
  - *Two texts are compared as a formula in a cell compares them, too:*
    capitals are set aside. `Cell G1 must equal "paid".` holds where G1
    says `Paid` or `PAID`, as `=G1="paid"` is TRUE in a cell, and `apple`
    stands before `Banana`. (`AXM.14`.)
  - *An `If` compares two values as a control does*, and so do
    *Otherwise, if*, `While`, and `Repeat until`. `If cell A1 equals cell
    A2, …` is true where A1 holds `=0.1+0.2` and A2 holds 0.3, and `If
    cell G1 is "paid", …` is true where G1 says `Paid`. A number is never
    the text of its digits: where H1 holds the number 5, `If cell H1 is
    "5", …` is false, as `=H1="5"` is FALSE in a cell. *Compile and Run*
    held those two equal, where *Interpret and Run* did not; now both say
    false. And a text beside a number no longer stops a compiled run in
    VBA's words, `Type mismatch`: `If cell G1 is 5, …` is false where G1
    says `Paid`. The text tests, `contains`, `starts with`, `ends with`,
    and `is divisible by` are as they were. (`AXM.14`.)
  - *A control can allow a difference.* `Cell B9 must be within 5 of cell
    C4.` holds where the two cells are no more than 5 apart. `Cell B9
    should be within 5% of cell C4.` holds where they are no more than 5
    percent of cell C4 apart: the percent is a percent of the value after
    `of`. The difference can be a cell, so that a person can change it
    without touching the sentence: `Cell B9 must be within cell D1 of cell
    C4.` A control that does not hold says how far apart the two were,
    `Does not hold: 106 against 100. The difference is 6, and 5 is
    allowed.` Each of the three values has to be a number. A date is one,
    and an empty cell counts as 0. A text cannot be measured, and its row
    says which value it was: `Could not be checked: the value before
    'must' is "Paid", which is not a number, and a difference is taken
    between two numbers.` `within` is the one way to allow a difference.
    `roughly`, `approximately`, `about`, and `around` are refused, in
    words that show how to write the control. (`AXM.14`.)
  - *A program of controls alone* writes nothing, so it gets no `Output`
    sheet. Say where its controls read, with `Go to sheet Summary.` above
    them or with the sheet beside each cell, `Summary!B9`. A control that
    says neither is refused by *Validate Instructions*, since it would
    read the program's own sheet. `Work on sheet`, `Switch to sheet`, and
    `Use sheet` do not count there: each makes a sheet that is missing,
    and a control would then hold on an empty sheet.
  - *A run that stops* at an instruction puts its sheets back, as it
    always did, and leaves each control marked `Not run yet.`
  - *In the CLI window*, and in a compiled program run from Excel's own
    Macros list, no row waits for a result: a control that does not hold
    is said as the run reaches it, and one that holds says nothing.
  - *Two words are reserved from this release:* `must` and `should`. A
    row that says either outside quotes is a control, so neither can name
    a figure or an action of your own any longer: `Set must to 5.` is
    refused, in words that say why.
  - *Not yet:* `and` and `or` inside a control; a control inside an `If`,
    a loop, or an action of your own; a control over many cells at once,
    `Every cell in column G must ...`; and `cell B9 of sheet Summary`.
    Each is refused by name. (`AXM.2`.)
- **A question mark ends a question, and Frazaro says it cannot answer
  one yet.** `Show cell A1?` was read as `Show cell A1.` and ran. A
  sentence that ends with a question mark is now refused, in words that
  say how to write it as an instruction. An exclamation mark still ends
  an instruction, as a period does.
- **The tutorial teaches the control.** Lesson 22 of the Apprentice,
  *Controls: what must be true*, is new, with an exercise of its own among
  the Apprentice's. The Reference lists the forms a control takes, with
  `must` and `should` among the reserved words, and the Wizard says how
  Frazaro tells an instruction, a control and a question apart before it
  reads a word of the sentence (AXM.2). Lesson 21 shows *What changed?*
  (AXM.11), and Lesson 12 and the Reference say how an `If` and a control
  compare two values (AXM.14).
- **Thirteen new sentences about sheets.** `Rename sheet Jan to January.`
  `Copy sheet Jan.` puts a copy right after the sheet it copies, under the
  name Excel gives it (`Jan (2)`), and `Copy sheet Jan and call it Feb.`
  names the copy. `Move sheet Jan after sheet Dec.` and `Move sheet Jan
  before sheet Feb.` `Add sheet called Notes after sheet Jan.` and `Add
  sheet called Cover before sheet Jan.` `Hide sheet Workings.`, and `Show
  sheet Workings.` or `Unhide sheet Workings.`, which mean the same.
  `Clear everything from sheet Scratch.` `Set n to the number of sheets.`
  and `Set here to the name of this sheet.`
  - *Naming a sheet.* One word, or a name in quotes. One word finds the
    sheet whatever its capitals, and a new sheet named by one word gets
    the word in lower case: `Rename sheet Jan to January.` names it
    `january`. Quotes keep a name as written, `Rename sheet "Jan" to
    "January".`, and a name of two words always goes in quotes: `Copy
    sheet "Template" and call it "March 2026".`
  - *Where the program is.* None of these moves the program to another
    sheet: the sentences after them go on writing where they were. `Add
    sheet called Notes.`, with no place, still goes to its new sheet, as
    it always has.
  - *The number of sheets* is the number a sentence can act on: Frazaro's
    own sheets are not counted, nor one hidden from Excel's Unhide list,
    and a sheet you have hidden is. Excel's own count would also take in
    the program's tab and the hidden copies *Undo Last Run* keeps.
  - *What is refused.* A name Excel will not take, a name already in use,
    hiding the only sheet showing or the sheet the program is working on:
    each stops the run in words, before anything changes. A sentence
    aimed at one of Frazaro's own sheets is refused sooner, as the next
    note says.
  - *Undo Last Run* puts back the names, the tab order and what was
    hidden, and takes away every sheet the run made: a sheet a sentence
    added, a copy a sentence named, and the copy that `Copy sheet Jan.`
    alone leaves under Excel's name, *Jan (2)* (U.36).
  - *Not yet:* the two values are read with `Set … to` and then used, so
    `If the number of sheets is more than 3, …` is two sentences; and a
    sheet's name is the word in the sentence, never a name the program
    holds (G-TABS).
- **Validate refuses a sentence aimed at one of Frazaro's own sheets.**
  `Delete sheet Frazaro.` passed *Validate Instructions* and then stopped
  the run. Now the row is refused when you validate, with the same reason,
  and so is any sentence that would copy, move, rename, hide, show, clear,
  write into or work on a program's tab, the log or an Undo copy, or give a
  sheet one of their names, in Spanish as in English. Placing a sheet beside
  one and reading a cell of one are fine. Two things differ for a program
  that ran before: such a row inside a `Try:`, or behind an `If` that was
  never true, did no harm when the program ran, and now the program does not
  pass Validate; and a value put into another program's tab by its name,
  which was done, is refused (U.34).
- **A word with an apostrophe in it is told what to write instead.** `Don't
  delete sheet Data.` and `Work on Bob's sheet.` were refused with a hint
  about a sheet's name with a space in it, which says nothing of `Don't`.
  Now the refusal names the word: `I don't understand the character ''' -
  it is part of the word 'Don't': write the words out in full (do not,
  cannot, it is), or put a name that has an apostrophe in straight double
  quotes, like "Bob's Sheet"`. A curled apostrophe is told the same. An
  apostrophe that begins a word keeps the hint it had (`LE.12`).
- **A phrasebook can name the words of its language that negate.** One word
  a line, `(negating-word "nunca")`, beside `keyword-alias`; the Spanish
  edition names twelve. Nothing you see uses them yet: they are for the
  suggestions a refused sentence will be given, none of which may leave such
  a word out. A phrasebook that names one does not load in 0.15.0 or older,
  so the Spanish one now says `(requires-version "0.16.0")` at its top, and
  an older copy of Frazaro refuses it by the version it needs rather than by
  the line it does not know (`LE.12`).
- **Undo Last Run no longer puts old instructions back over new ones.** A
  program that named its own tab after the word "sheet", if only to read a
  cell of it, had the tab copied before the run with the sheets it changes.
  *Undo Last Run* put that copy back too, and instructions you had changed
  since the run were lost. The tab of the program that runs is no longer
  copied, and a copy an earlier version left is not put back (U.34).
- **Undo Last Run reaches two sheets it missed, and leaves one it should
  never have touched.** *A sheet with a long name.* A sheet whose name is
  longer than 21 characters, or 15 where the program has a long name of its
  own, was not copied before a run, so a stop or *Undo Last Run* left it as
  the run left it, and nothing said so. It is copied now, whatever the
  length of its name. *A sheet named in another language.* The sheet that
  `Trabaja en la hoja "Datos".` works on was not copied either, nor its like
  in Danish, German, Esperanto, French or Latin: the copies were chosen by
  the English word "sheet". They are chosen by what the sentence means now.
  *A sheet you made yourself.* Where a program's text held a name after the
  word "sheet" and no such sheet existed, in a quoted text for one, and you
  later made a sheet of that name by hand, *Undo Last Run* deleted it. It
  now removes only the sheets the run made. One thing differs for a program
  that ran before: a sheet that a button's sentences, or a `When the sheet
  changes:` block, make after the run has ended is no longer removed by
  *Undo Last Run*, where it was when the program's text named it (U.35).
- **Undo Last Run removes every sheet the run made.** The copy that
  `Duplicate sheet Summary.` or `Copy sheet Jan.` makes is named by Excel,
  *Summary (2)*, while the program runs. *Undo Last Run* left it standing:
  it removed a sheet only where the program's text says the sheet's name.
  It now removes every sheet the run made, whatever the sheet is called,
  and a run that stops does the same when it puts the sheets back. A sheet
  that was there before the run is never removed, renamed or not, and
  neither is a sheet you make after the run has ended (U.36).
- **"Replace … in the formulas of …" can no longer write a formula Frazaro
  refuses everywhere else.** Since 0.8.0 a formula a program writes is
  refused by name when it reaches outside the workbook on its own:
  `WEBSERVICE`, `HYPERLINK`, a DDE link and their kin. A formula changed by
  Replace was not, so replacing `LEN` with `WEBSERVICE` in a column of
  formulas wrote the call. Now every formula the replacement would make is
  checked before any cell changes, and one that reaches outside refuses the
  whole sentence, naming the function and the cell, with every formula left
  as it was. The sentence finds its text as the values sentence does,
  anywhere in a formula and in any case, so `*`, `?` and `~` are the
  characters they are, where Excel read them as wildcards. A cell a dynamic
  array only spills into is left alone. One cell of an array formula entered over several cells
  cannot be changed alone, and Excel says so, as it does to `Put formula …`
  (SEC.19).
- **A workbook a program opens is opened as you would open it by hand.**
  Under Interpret, `Open workbook …` opened the file the way Excel opens a
  file for code, which runs its `Workbook_Open` macro with no prompt,
  whatever your Trust Center would have said. Now the Trust Center decides,
  as it does when you open the file yourself: a workbook you already trust
  (in a trusted location, from a trusted publisher, or one you have enabled
  before) opens with its macros running; one Excel does not trust yet
  opens with its macros off and Excel's own yellow bar offering to enable
  them, or as your macro settings otherwise say; and one Windows marks as
  from the internet stays blocked. Excel's own
  setting is put back after the open, also when the open fails (SEC.20).
- **The same holds under Compile.** A program run with *Compile and Run*,
  and a standalone workbook exported from Frazaro, opened a workbook with
  Excel's own open for code, the one described above: the opened file's
  `Workbook_Open` ran with no prompt. `Open workbook …` now opens through
  one helper on both backends, so the Trust Center decides there too. A
  program row written in VLA as `(. workbooks open "…")` is opened that
  way under Interpret, and is still Excel's own call under Compile
  (SEC.24; the row is filed with SEC.30).
- **The feedback log no longer keeps a sentence that names a secret.** A
  sentence Check does not understand is kept on a hidden sheet of the
  workbook, so that *Copy Diagnostic Report* can show what people tried to
  say, and that sheet travels with the workbook. A sentence that names a
  password, a secret, a token, an API key or a credential is no longer
  kept, nor the message beside it, which can quote it; the report shows
  that a sentence failed on that row and says why it is not shown. A
  sentence an earlier version logged is still in that workbook's log
  (SEC.21).
- **The first sentence *Validate Instructions* refuses in a workbook
  leaves you on the sheet you were on.** That refusal makes the hidden
  sheet the feedback log is kept on, and making it left the workbook's
  last tab showing: once, since a later refusal found the sheet already
  made. The sheet in view now stays in view (`AXM.2`).
- **The sample workbook is in the repository.** The README's first steps
  and the tutorial's first run open `examples/Frazaro Sample Data.xlsx`,
  and every sample procedure runs on it, but the file was never among the
  files on GitHub: a rule that keeps workbooks out of the repository had
  kept it out too, from the day the samples were added (2026-09-18). It is
  there now, the README links to it and to the first sample's two files
  directly, and the first sample's Word file says `Week 39` again, as the
  tutorial does, where it said `Week 40` (`LE.6`).
- ***Copy Diagnostic Report* names files, not folders.** The report listed
  every phrasebook this computer has answered for, and a program's imported
  file, each by its whole path: your Windows user name and where you keep
  your files, in a text meant to be pasted into an email. It now gives each
  file's name alone. *Forget Phrasebook Approvals*, on your own screen,
  still shows the whole path (SEC.25).
- **`Put cell A1 into cell B1.` works under Interpret, and a copied or
  listed value can no longer become a formula.** Under Interpret the
  sentence stopped with Excel's own "Object doesn't support this property
  or method", where Compile copied the value. It now copies the value: a
  number as a number, a formula as the value it shows, a range cell for
  cell. On the way, a text that begins with `=`, `+`, `-` or `@` stays the
  text it is, by the rule a single value already obeyed; the rule did not
  reach a value copied from a cell or written as a list, so a text
  beginning `=` in a list became a formula. A loop over a range's rows
  (`for-each-row`, in a program row written in VLA) no longer turns such a
  text into a formula when it writes the rows back, under Interpret and
  Compile alike. A list written to cells under Interpret no longer ends
  the run with "Type mismatch" after writing it (SEC.26).
- **A program row written in VLA can no longer call Excel's own Replace.**
  `(. r replace :what a :replacement b)` reached Excel's Replace on the
  range, which rewrites formulas with no check and enters a changed value
  again as if typed. Under Interpret the same row now runs Frazaro's own
  replace, the one behind `Replace … in …` and `… in the formulas of …`:
  every formula it would make is checked before any cell changes, a
  refusal changes nothing, and a value that comes to begin with `=` stays
  text. What changes for such a row: `*`, `?` and `~` are the characters
  they are; a row that leaves `LookAt` or `MatchCase` out gets a part of a
  cell and any case, where Excel reused whatever the last Find had set;
  and only a text for a text is offered, not Excel's other Replace options
  (SEC.22).
- **A formula can no longer call the add-in's inner functions.** While Frazaro
  was loaded, a formula in any open workbook could call the add-in's own
  functions by name, and one of them read a text file from your computer into
  the cell. Such a workbook needs no macro, so Excel gave no warning. Now the
  functions that read a file, write a setting, load a phrasebook or run a
  program refuse a formula: the cell shows `#VALUE!`, and nothing is read or
  changed. Frazaro's worksheet functions, `SQL`, `DATALOG`, `PROLOG`,
  `OPTIMIZE`, `OPTIMIZE_STATUS` and `OPTIMIZE_VIOLATIONS`, answer as before,
  and so do the ribbon, the console and your programs. *Optimize Selected
  Cell* now reads the arguments of the cell it solves from their text and
  evaluates none: a text in quotes, a cell, a range, a Table, or a name for
  one. Rules written as a formula are refused, with the way round it: put
  the formula in a cell of its own and refer to that cell. Present in every
  version before this one, and still open, below, for two ways that are not
  yet measured (SEC.35).
- **Git can say what changed in a workbook.** `git diff` of an `.xlsx` says
  only that its bytes differ. With one line in the repository saying which
  files are workbooks and two settings each person types once, the command
  line program answers instead, in rows: the sheets, the names, and cell by
  cell the old beside the new. `git blame` says who last changed a formula
  and when, and `git log` prints a workbook's whole history. A file that
  does not open is one row that says so, where it used to stop the command,
  and a workbook cannot send control characters to your terminal. The three
  lines are in the command line's reference, *Workbooks under git*
  (PORT.19).
- **`frazaro diff` knows a row or a column that was put in or taken out.** One
  row put in near the top of a list of 200 used to print 580 changed cells.
  Now it prints six rows: `(row-added "Ledger" 11)`, the four cells the new
  row holds, and the total that changed. A cell that only moved is not a
  change, and neither is a formula Excel rewrote because of it.
  `--by-address` compares each cell with the one at its own address, as
  before. A script that reads this output will meet four new rows,
  `row-added`, `row-removed`, `column-added` and `column-removed` (PORT.19).
- **`frazaro reflect` refuses a word it does not know**, where it passed over
  one, so `--look` typed for `--looks` no longer prints the wrong answer.
  Its file may now stand before or after the other words (PORT.19).
- **What changed? A button says what is different between two versions of a
  workbook.** Open the older workbook and the newer one and choose *What
  changed?*, the first button of the ribbon's Auditing group. Frazaro asks
  which of the two is the newer, and writes a list on a sheet of a new
  workbook, a line a change, in three parts. *What was done* is said as
  instructions, the way you would say them to Frazaro: `Put 35 in cell
  Ledger!B2.`, `Insert 2 rows at row 6 of sheet Ledger.` *Errors that
  appeared* names every cell that shows an error and did not before. *What
  moved because of it* lists the cells whose formulas nobody touched and
  whose values changed, folded away until you want them. Beside each line
  stand what the cell held before and after, with its formulas, and the
  line's cell is a link to its place in the workbook. A row that was put in
  is one line, and the rows under it are not listed as changed. The list
  reads the two workbooks as Excel holds them, so it sees an edit you have
  not saved. It changes neither workbook and opens and saves no file: the
  list is a new workbook, yours to save or to close. It compares what the
  cells hold, the sheets, the names and the Tables; formats, comments,
  charts and macros are not compared. Four things to know. A row or a
  column in the list is said with its sheet, which is not yet a sentence
  Frazaro runs, so the list is for reading and is not yet a program. A date
  in an instruction is the number Excel keeps for it, with the date itself
  beside it in the Before and After columns. A list you save keeps the two
  workbooks' file paths in its links. And Excel may ask before it follows
  one of those links, naming the workbook's file: choose Yes to go to the
  cell. The comparison is the command line
  program's, written a second time inside the add-in, because one of
  Defender's rules for Office, where an organization has switched it on,
  stops Excel starting another program; one file of 91 pairs of workbooks,
  each with the rows it must give, holds the two writings to each other
  (AXM.11).
- **The command line program audits a phrasebook.** A proof shows that a
  rule reads its sentence. No proof shows a rule that can never fire,
  because an earlier rule reads every sentence it could: its proofs still
  pass where the earlier rule writes the same. The add-in's build refuses
  a phrasebook that holds one, and only Excel could ask. Now `frazaro
  audit-phrasebook english.vla phrasebook.vla` asks it of a phrasebook of
  your own over the shipped one. Each defect is one line after `AUDIT:`,
  in the add-in's words, and the last line is `CLEAN`, exit 0, or
  `DEFECTS n`, exit 1. It looks for three: a rule whose every sentence an
  earlier rule reads, a word of a rule that the expression before it would
  take, and a word the engine drops standing before a slot. A folder that
  holds a `distro.vla` is audited whole, a line a book. The audit is a
  test of the core as well, so the shipped phrasebooks are judged at every
  push and no longer only at a build in Excel (F.4).
- **The command line program says what an edit to a phrasebook changes.**
  A proof holds one sentence somebody wrote down to one translation. An
  edit to a rule can change what the rule makes of a sentence nobody wrote
  down, and nothing said so. `frazaro diff-phrasebook
  before\phrasebook.vla phrasebook.vla --over english.vla` has both
  phrasebooks read every sentence either can be asked, each shape of each
  rule and each proof's, and prints a row for each sentence they read
  differently: `changed`, both read it and write other VLA; `lost`, the
  first read it and the second refuses it; `moved`, the same VLA by
  another rule; `gained`, refused before and read now. With one phrasebook
  named, the rows are what it adds to the shipped one and what it takes
  from it. The command line's reference has an example of each of these.
  - *Kept, as an exit code.* With `--kept` the command exits 1 where a
    sentence is changed or lost, so one line of a script holds a
    phrasebook to its last version.
  - *Across a release of the shipped phrasebook.* `--old-over` and
    `--old-prelude` name what the older side stood over and under, so a
    phrasebook of your own is read over the last release's `english.vla`
    and then over this one's. A rule put into the shipped phrasebook can
    take a sentence yours read, and this is what shows it.
  - *Against a record.* With `--readings`, the older side is a file of
    readings written when it was current, a row a sentence. It shows a
    sentence that a new release's engine reads otherwise with no
    phrasebook touched, which two phrasebooks read by one program cannot.
    The program does not write such a file yet (CO.2).
- **The add-in and the command line program read every sentence alike, and
  a file holds them to it.** They are two engines, one in Excel and one in
  Rust. What held them to each other was the sentences somebody wrote
  down, the English phrasebook's 800 proofs, about one in four of the
  sentences its rules can read. Now the add-in writes how it reads every
  sentence `english.vla` can make, 3,339 of them, each with the rule that
  read it and the VLA it wrote or the refusal it met, into
  `scripts/polyglotta/english_readings.txt`, and a test holds the command
  line program to that file row for row. At its first writing the two
  agreed on every sentence. A second test holds which rule each proof
  fires to the add-in's own coverage report, and every rule of the English
  phrasebook and of each dialect over it to a proof that fires it. The
  file is the English phrasebook's alone: no dialect has one yet (AS.1,
  CO.2).
- **A release is held to the one before it.** A sentence that worked in
  the last release must mean in this one what it meant then: that is
  Frazaro's rule, and the proofs alone held it, for the sentences somebody
  wrote down. The release script now asks the rest, and refuses to publish
  on any answer but yes. Every sentence the last release's phrasebooks
  could be asked, each shape of each rule and each proof's, of the English
  phrasebook and of every dialect over it, is read again by this
  release's, and a sentence that writes other VLA or is refused stops the
  release, named with both of its readings. For 0.16.0 that is 3,339
  sentences of the English phrasebook and 56 to 66 more for each of the
  seven dialects over it: none reads differently, and 1,864 that 0.15.0
  refused are read now, the wordings and sentences of the notes above.
  The program the last release shipped is asked too. `instructions.txt`
  as 0.15.0 left it is translated by this release, and each row must be
  the row 0.15.0 recorded: 4,538 rows of 862 steps, and every one stands.
  That shows a change in the engine in this release already, which one
  program reading two phrasebooks cannot. No line may leave that file,
  either. It has only grown through 26 releases, so the last release's
  holds every sentence Frazaro has shipped, and the script now keeps it
  so. From the next release the script also asks every row of
  `english_readings.txt` as this release leaves it. What it names and
  does not judge is a macro written again, since it compares what a
  sentence writes before its macros are expanded. In 0.16.0 there are
  six: `activate-sheet`, `copy-range-to-sheet`, `open-workbook`,
  `put-into-cell-of-sheet`, `set-tab-color`, and `sheet-count`. It shows
  what they changed all the same. It compiles 0.15.0's program to VBA as
  this release does and lists the lines that differ from the 7,284 that
  0.15.0 recorded: none is gone, and 15 are new, each a check that the
  sheet a sentence names exists, made before the sentence acts on it. A
  change of meaning that is meant has one way through. It is written in
  `scripts/spellings_changed.txt`, as the row the script finds, under a
  line that gives the reason, and the script then prints it as accepted
  and counts it instead of stopping. A spelling retired would leave the
  program the same way, with the sentence to write instead beside it,
  and the script would then read the last release's program with that
  sentence in the line's place. That file holds no row for 0.16.0. The rule
  about the program's lines also runs with the other checks on every
  push now (`tools/check_corpus_grows.ps1`), so a line reworded is
  caught on the day and not at the release. What the script does not
  see is a sentence whose reading turns on a value that no rule's
  shape, no proof, and no line of that file tried (CO.2).
- **Frazaro has a privacy policy, in effect from this release.**
  `docs/PRIVACY.md` says what Frazaro keeps on your computer and inside
  your workbooks, how to remove each, and what reaches Spreadsheet Company:
  nothing, unless you send it yourself.
- **The installer says who publishes it, and its uninstaller is signed.**
  Windows lists Frazaro under *Installed apps* with the publisher
  `Spreadsheet Company LLC`, where it read `Frazaro`. The uninstaller the
  installer puts on your disk, `unins000.exe`, carries the same signature
  as the installer, where it carried none. And the page the installer ends
  on no longer calls SEC.1 and SEC.2 open, which they have not been since
  `0.5.2`: it points to the list in `README.md`, the one place that list
  is kept (DI.7).
- **An uninstall finds Excel's entry in whatever form Excel wrote it.** An
  uninstall could take the add-in's file and leave Excel's entry for it,
  so that Excel said at every start that it could not find the add-in.
  That happens where Excel has written the entry again in its own form,
  which it is reported to do when you untick and tick the add-in in its
  Add-ins box: Frazaro looked for the entry by comparing it with the
  file's path letter for letter, and did not find it. Now the entry is
  found in whatever form it stands, in
  quotes, behind a switch such as `/R`, in other capitals or as the file's
  name alone, and the add-ins listed after it move up, so that Excel goes
  on loading them. Three things an uninstall left are removed with it:
  Excel's note of the add-in among those it knows and has not ticked, your
  answers about phrasebooks, which stayed in the registry, and a small
  script the standalone copy left in your temporary folder.
  - *The installed copy.* Windows' uninstaller does the whole job, and it
    asks for Excel to be closed first: Excel writes its list of add-ins as
    it closes, and could put the entry back. Choose Retry once Excel is
    closed; Cancel leaves Frazaro installed and nothing changed. The
    ribbon's *Uninstall Frazaro* now only starts that uninstaller, which
    asks its own question: Frazaro's own "Continue?" box is gone from this
    path, and nothing is changed until you answer the uninstaller. A
    silent uninstall (`/VERYSILENT /SUPPRESSMSGBOXES`) run while Excel is
    open cannot ask, so it changes nothing and ends with exit code 1.
  - *Your own files stay.* Every installer before this one deleted the
    folder Frazaro is installed into, `%AppData%\Frazaro`, with everything
    in it, so a phrasebook or a script you had put beside the add-in went
    with it. The uninstaller now removes what Setup installed and the
    console's history, and the folder only when nothing else is in it. A
    file of yours stays where it is, and the uninstaller then ends with
    one more box, which names the folder and the files it left there.
    Delete the folder yourself when you no longer need them. Where it
    left nothing of yours there is no such box. Installing this version
    over an older one is enough to get this: you do not need to uninstall
    first.
  - *The standalone copy.* The ribbon's *Uninstall Frazaro* asks once and
    says what goes: the entry, the file, your phrasebook approvals and the
    console's command history on this PC. Excel may still show the name,
    unticked, in its Add-ins box; choose it there and Excel offers to take
    it off the list. On 2026-12-28 one uninstall of such a copy left the
    add-in's file in its folder, for a reason not yet known, and a second,
    of a copy alone in a folder of its own, removed it: if yours stays,
    close Excel and delete the file.
  - *One thing to know.* The approvals and the history are kept for your
    Windows account, not for one copy of Frazaro. If you keep a second
    copy, uninstalling the first makes the second ask about its
    phrasebooks again (SEC.33).
- **A name that names cells costs what its address costs.** For a program
  built on the language's machine (`vla-lang`): a formula that reads a defined
  name whose text is one reference with every `$` written, `Rate` for
  `Rates!$B$2`, is planned as the same formula written with the address. It is
  computed at the frames the cells it names change and at no other, where
  every reader of a name was computed at every frame. No cell shows anything
  else, a save still prints the formula with its name, and a name of any other
  text, a formula or a reference that moves with its reader, is read as before
  (KERNEL.78).
- **A comparison sends an exact half where Excel's `=` sends it.** For a
  program that computes with the command line program or the crates: two
  numbers are equal to `=`, `<`, `>`, `COUNTIF` and their kin where their
  fifteen significant digits are equal, and a number that stands exactly
  half way between two numbers of fifteen digits now counts as the one
  further from 0, where it counted as the one whose last digit is even.
  `12345/65536` is 0.1883697509765625: it now equals 0.188369750976563 and
  is greater than 0.188369750976562, as Excel 365 holds the three. Few
  numbers are such a half, since its digits must end at the sixteenth, in
  a 5. What a cell shows of such a number, and what `ROUND` makes of it,
  are as they were. (`AXM.14`.)

- **`SIN`, `COS`, `^`, `EXP`, `LN` and `LOG` are the same number on every
  machine, and each is the nearest number there is.** For a program built on
  the language's machine
  (`vla-lang`), and for `frazaro calc`: the sine and the power are the
  language's own text now, where each was the platform's library's, so a frame
  computed natively is the frame a browser's module computes, to the last bit.
  A power is correctly rounded: of all the numbers a cell can hold, `x^y` is
  the one nearest the true power, which anyone can check with a calculator of
  many digits. Where a power is exactly a number a cell holds, or exactly
  halfway between two, that is proven; everywhere else an answer is given only
  once the arithmetic's own margin of error leaves one candidate, in up to
  4,096 binary digits where the hardest power met takes 160, and no theorem
  says a harder one cannot exist. So every power of ten is the number
  its digits spell, `10^-5` being 0.00001 where a browser's module had the
  number just under it, `x^0.5` is the square root to the last bit and `x^2` is
  `x*x`. The sine is rounded the same way, for an angle of any size, and has
  a cosine beside it, `COS`. Eight functions are new to both: `COS`, `EXP`,
  `LN`, `LOG`, `LOG10`, `SQRT`, `PI` and `POWER`. e to a number and each
  logarithm are the nearest number as a power is; a logarithm that is a whole
  number or a fraction is exactly that, `LOG(8,2)` being 3 and `LOG10(1000)`
  3; and the square root is the processor's own. A power that was not the
  nearest moves, by a unit in the last of a
  double's seventeen digits, under the fifteen a cell shows and a comparison
  reads: in a browser 7.3% of the powers of the tests' table, natively on
  Windows 0.04% of them. One corner of a browser's moves further: a base within
  a millionth of 1 raised to an exponent past two billion was right to thirteen
  digits and is right to all of them. A sine that was not the nearest moves
  the same way, 2.6% of the tests' table in a browser. Excel's own sine and
  whole power are less exact in places, a sine of an angle in the millions
  and a power such as `1.0001^10000`: there the two programs agree to
  eleven digits or more and Frazaro's are the true ones, and `SIN(PI())` is
  1.2246467991473532E-16 here where Excel says 1.22514845490862E-16. A
  negative number has its odd roots, as it has in Excel: `(-8)^(1/3)` is -2
  and `POWER(-32,0.2)` is -2, where each was `#NUM!`, and an even root of one,
  `(-8)^(1/2)`, is `#NUM!` still. `SIN` and `COS` answer at an angle of any
  size, where Excel answers `#NUM!` from 134,217,728. A power
  takes about
  twice as long to compute as it did, a seventeenth of a microsecond in a
  browser, and a sine, a cosine, `EXP` or `LN` a tenth to a sixth of one; no
  answer depends any longer on how it is computed, so each can be made faster
  without a number moving. A Rust program that computes a sheet's numbers
  again, a game's reference, calls the same functions as
  `vla_lang::calc::math`. The crate still depends on nothing. One file,
  `src/calc/libm.rs`, is a port under the MIT license, the sine and the power
  the crate's tests compare its own with, so the crate's license reads
  `Apache-2.0 AND MIT` (KERNEL.77).

- **A macro can give the rows of a block words of their own and tell a word
  from a value, and a library can refuse in its own words.** For a source
  written in the language (`vla-lang`), a cartridge's or a kit's.
  `bind-expand` bound one word, `self`, the place a verb writes. It now
  binds any words its form names,
  `(bind-expand ((rate Patch!$B$4) (depth Patch!$B$5)) form ...)`, each
  standing for one cell wherever it is written as a value in the forms, so a
  macro can lay out a block of rows and let each row's formula name the
  others by their words: `(* rate depth)` writes `=Patch!$B$4*Patch!$B$5`,
  and `(last depth)` the cell as the frame before left it. A word names one
  thing, so a word that is already a macro's name, a define's word, a form of
  the language or a reference is refused by what it already is. A macro's
  own parameter cannot be written where a binding's word goes, since a
  parameter is never replaced at that place and the form would bind the
  parameter's name: it is refused where the macro is read, and the refusal
  says the two ways out, another name for the word, or the bindings
  computed, `(bind-expand (list (list word reference)) form ...)`, which
  binds the word the parameter holds (VLA.23). `(word? x)` is `true` for a
  word and `false` for a text, a number and a list, so a macro that took an
  expression or a value can take a bare word too, a row's own (VLA.24). And
  `(refuse-expand "a row is a knob, a keep, or a jack, and " row " is none of
  the three")` stops the expansion with exactly those words, a list among
  them written as it stands, so a library says what is wrong with its
  caller's form. Every source that expanded before expands to the same text,
  but for two it now refuses: a macro whose own parameter is named `self`
  and which binds `self` to anything other than that parameter alone, and a
  macro or a define named `word?`, the name being the language's now. A
  word bound to itself, `(self self)`, stands as before, and has a name,
  Kierkegaard's Trilemma, after his definition of the self as a relation
  which relates itself to itself: the parameter that defines, the word it
  defines and the binding between them are three that name one place.
  Three of `bind-expand`'s refusals read differently, and a form that bound a
  second word, refused before, now binds it (VLA.21, VLA.22).
- **For the crates' users**, what joins the public surface. `frazaro-core`
  gains six modules. Under `english`: `audit`, the phrasebook audit
  (`lines`, `report`, `english_audit_phrasebook`, `english_audit_text`);
  `coverage`, which rule each proof fires (`Firings`, `load_counting`,
  `load_chain_counting`, `unproven`, `report`,
  `english_rule_coverage_report`); `readings`, every sentence a phrasebook
  offers and how it is read, two phrasebooks compared, and a record
  compared with a phrasebook (`load_chain`, `sentences`, `reading`,
  `Side`, `Kind`, `Change`, `Comparison`, `compare`, `line`, `asked_line`,
  `readings_report`, `english_readings_report`, `recorded`,
  `compare_recorded`); `act`, what a row is before a word of it is
  parsed (`Act`); and `tutor`, a refused sentence read a second time and
  answered with the sentences one repair away that the grammar reads
  (`Tutor`, `second_reading`, `Lesson`, `Offer`, `Repair`, `Reading`,
  `Word`, and its bounds `BUDGET`, `LONGEST`, `MOST` and `REACH`).
  `english::words` gains `is_negating_word`, `negating_words`,
  `color_words` and `expr_op_words`, and `english::grammar::Grammar` gains
  `negating_words`, a loaded phrasebook's own. Under `reflect`: `align`,
  the rows and columns that moved between two versions of a sheet. One
  list that may grow grew:
  `reflect::diff::Change` gains `RowAdded`, `RowRemoved`, `ColumnAdded`
  and `ColumnRemoved`. `vla-lang` gains `calc::math`, above. The command
  line program gains two commands, `audit-phrasebook` and
  `diff-phrasebook`.

### Known open security items

**Closed this release:** SEC.19, SEC.20, SEC.21, SEC.22, SEC.24, SEC.25 and
SEC.26. Standing advice unchanged. Opened by them, each found while closing
one: SEC.23, the standalone export still opens its own copy the way Excel
opens a workbook for code; SEC.30, a compiled program writes its values
itself, so the rule that keeps a text beginning `=` as text does not reach
it, and a compiled program row written in VLA still calls Excel's own
Replace and Excel's own open; both are behind Excel's *Trust access to the
VBA project object model*. SEC.34 is a question half answered: whether
Excel treats a text beginning with a full-width `＝` as a formula. On an
Excel in English it does not; an Excel in an East Asian language has not
been measured. Filed in
this release from the whole-tree audit of 2026-09-27, none of them new in
this version: SEC.27, what a shared workbook carries with it; SEC.28, a
value spliced into a `=DATALOG(…)` formula; SEC.29, raw-VBA consent that
survives a change of line breaks; SEC.31, a line break inside a text
copied into a compiled program; SEC.32, no way back from a declined
phrasebook without the ribbon. SEC.33, an uninstall that could leave
Excel's add-in entry behind, was filed with them: this release builds its
fix, above, and an installed copy uninstalled on 2026-12-28 left nothing
behind. That item stays open for what is not yet measured: the form a
current Excel writes its entry in after you untick and tick the add-in,
a PC that lists other add-ins, and the standalone copy's uninstall.
Found on 2026-12-18 while this release was built,
measured on the development copy, and present in every version before it:
SEC.35, while Frazaro was loaded a formula in any open workbook could call
the add-in's own functions by name, and one of them read a text file into
the cell. This release closes that way, above. The item stays open for what
is not yet measured: a formula kept in a name, a conditional format or a
validation rule, and a button drawn on a sheet. Until it is closed, untick
Frazaro in Excel's Add-ins box before you open a workbook from someone you
would not accept a macro from. The
full list of open items is in `docs/BETA_REARVIEW.md`, in plain words in
`README.md`.

## 0.15.0

### What changed

- **A dynamic formula costs what its legacy twin costs.** An engine computes
  a dynamic-array formula, as Excel 365 stores a formula typed where it could
  spill, by the program and the runs its legacy twin keeps, wherever its
  formula holds no array and asks no `ROW` or `COLUMN` of many cells: 140,000
  lookups, each its own dynamic formula, take 7.5 ms a whole frame where they
  took 37 ms, their legacy twin's 7.6, and hold the twin's bytes to the byte.
  Where its reading parts from the twin's, a range or a name where one value
  is wanted, or an `INDEX` picking many cells, the cell is computed whole as
  before, so that no value moves; a legacy array formula is still computed
  whole at each cell (KERNEL.55, its first slice).
- **A formula computed alone is as fast as in 0.13.0 again.** In 0.14.0 an
  engine computing a formula alone, a cell no fill computes beside it, called
  the machine at every cell the formula read where 0.13.0 read it in place,
  in a build optimized for size, as Frazaro's page and its benchmarks are
  built: such a cell took 31 ns where 18, and 20,000 running balances, each
  reading the one above, took 0.85 ms a frame where 0.59. They take 0.59
  again; a build optimized for speed, cargo's default, had lost about 2% and
  has nearly all of it back (KERNEL.74).
- **A legacy array formula entered over a block computes every cell of
  it.** An array formula entered with Ctrl+Shift+Enter over a block of
  cells, read from an xlsx file's `ref` or an OpenDocument matrix's span, is
  computed once and its array laid into the block as Excel lays one: a row
  repeated down the block, a column across it, one value everywhere, and
  `#N/A` past the array. `frazaro calc` prints a row for each cell of the
  block, its formula the block's, where it printed the first cell alone and
  read the others as the values the file held; a formula reading the block
  reads the computed values. The writer writes such a formula over its
  block, as Excel saves one (KERNEL.55, its second slice).
- **`#SPILL!` is an error value of the language**, `ERROR.TYPE` 9, read from a
  file and from a cell's text where it was read as `#VALUE!`; no formula
  writes it, and a build caches none, as `#CALC!` (KERNEL.55).
- **A dynamic formula spills.** `frazaro calc` computes a dynamic-array
  formula whose answer holds many values and lays it into the cells beside
  and below it, as Excel 365 does, each spilled cell a row of its own, its
  formula its anchor's, where the formula showed `(not-computed "a spill")`
  and the cells it spilled into were read as the values the file held. A
  formula reading a spilled cell, by its address, by a range or through
  `A1#`, reads the computed value. A spill that would meet a value, a
  formula, a merged range, a legacy array formula's block or the sheet's
  edge is `#SPILL!`, as Excel blocks one. Two spills that may meet are
  labelled `a spill meeting another`, since Excel decides which of them
  spills by the order it computes them in; one whose formula bounds no
  extent and whose file saved none, a `SEQUENCE` of a count read from a
  cell, is labelled `a spill no plan bounds` where it answers many values
  (KERNEL.55, its third slice).
- **A build writes a spill as Excel saves one**: the formula over the cells
  it spills into, each holding its value, so that a reader that does not
  calculate shows the whole spill, where it wrote the formula over its own
  cell and nothing beside it (KERNEL.55).
- **A build stores each formula as Excel 365 stores the same text typed.**
  A sentence's formula is written as a dynamic-array formula wherever its
  legacy reading could differ, as the reference's `Formula2` and a person's
  typing store it, and as a legacy formula everywhere else, where it was
  dynamic exactly where it called a function that can answer an array. So
  `=A1:A3`, `=A1:A3*2` and `=ROW(A1:A3)` are dynamic and spill where they
  met their range at the formula's cell, and `=INDEX(A1:C3,2,3)`,
  `=LOOKUP(4,A1:A6)` and `=SUM(INDEX(A2:L2,1,0))` are legacy. The rule is
  held to Excel's own saves of 90 texts typed, each stored as Excel stored
  it. A program built again may spill where it met a range at the cell, or
  answer `#SPILL!` where a neighbor blocks the spill; a formula that means
  the intersection says so with `SINGLE`, or with `@`, which is now read as
  `SINGLE` of the reference after it, where it was refused, and written as
  Excel writes it: left out of a legacy formula, and `_xlfn.SINGLE` in a
  dynamic one (KERNEL.55, its fourth slice).
- **Every record says a formula's kind, and a spill's cells.** The view
  record, `frazaro view`, and a workbook read back, `frazaro reflect` with or
  without `--looks`, write `dynamic` after a dynamic-array formula's text and
  `array` after a legacy array formula's, where a door's record wrote none,
  so that an engine loading a door's rows computes each formula as the file
  holds it. After an array formula's `value` row, a `spill` row names the
  range its answer fills, `(spill "Model" "A1" "A1:B3")`, and each other cell
  of it is a `value` row with nothing before it, where reflect wrote a `cell`
  row holding the file's value, so that a reader no longer takes a spilled
  cell for a constant; a blocked spill has none. A host drawing the record
  meets the new row and a `value` row at a cell holding no formula: Alonzo's
  page draws the values as before and counts the `spill` row unknown until it
  learns it. An engine's load takes the words, a `spill` row after an array
  formula's anchor, and the `value` rows of the cells it fills, which it
  lays again as the spill's, and their `style` rows, which it sets aside
  (KERNEL.55).
- **`A1#` is read**, as Excel's file spells it, `ANCHORARRAY(A1)`, and written
  as `_xlfn.ANCHORARRAY(A1)`: the extent the anchor spilled into, `#SPILL!`
  for one blocked, and `#REF!` for a cell holding no dynamic formula, where
  `ANCHORARRAY` was a function not computed, in an engine as in the doors
  (KERNEL.55).
- **An engine refuses a dynamic formula whose text bounds no answer.** An
  engine fixes, when it loads a grid and when a formula is written, the
  cells each dynamic-array formula may spill into, by what its text says:
  `=SEQUENCE(4)` four rows, `=A1:B3*2` three rows of two, `=FILTER(A1:A100,
  ...)` at most its hundred, and `=INDEX(B2:B9,C1)` the eight rows of its
  column, since a 0 in `C1` picks them all. A dynamic formula whose size is
  read from a cell, `=SEQUENCE(B1)`, or comes from `OFFSET`, `INDIRECT` or a
  function of one's own, is refused by name at the load, by its line, and
  at a write, the grid as it was: `The formula in S!B1 is a dynamic-array
  formula whose text does not bound its answer, so this version cannot plan
  the cells it may spill into. State the size in its text: SEQUENCE(4), not
  SEQUENCE(B1).` (`calc-spill-unbounded`). The same text written legacy,
  without the word, loads as before (KERNEL.55, its fifth slice).
- **An engine spills.** An engine computes a dynamic-array formula whose
  answer holds many values and lays it into the cells below and beside it,
  as Excel 365 does and as `frazaro calc` does, where it labelled the
  formula `(not-computed "a spill")`: each cell it fills holds its value,
  read by its address, by a range and through `A1#`. A spill that would
  meet a value, a formula, a merged range or the sheet's edge is `#SPILL!`,
  and the cells its last answer filled are emptied; two spills that may
  meet are labelled `a spill meeting another`, as the door labels them, and
  a formula reading an empty cell either may fill answers the label. A
  formula whose answer comes to one value computes at its cell as before,
  and a grid that never spills computes as fast as it did. An engine's
  record prints a spill's `spill` row and its cells' `value` rows, as the
  door's does (KERNEL.55, its fifth slice).
- **A save keeps a spill.** An engine's save, each sheet's `fills` view,
  prints each spill's `spill` row and the values it laid, and the extent a
  spill grew past the cells the sheet holds; a load lays the values again
  where the formula's text bounds them so, so that a grid saved and loaded
  shows its spills before its next frame, and a formula reading the last
  frame's values through a sheet's twin, `Sheet.last`, reads them at the
  first frame after the load. A load now reads a record's `extent` row. A
  window's changes name each cell a spill filled or emptied, and the formula
  whose spill moved, where they answered whole, and a spill that shrinks no
  longer makes the next frame compute every cell. `view_text_fills` of a
  door's model prints a spill as its grid view does, a value the model
  holds in a spill's cells the spill's, and `Draft::of_workbook` of a
  workbook read from a file takes those values as the spill's, where they
  were cells of their own that blocked it; `Values` gains a provided method
  saying which, `box_cells_spilled` (KERNEL.55, its fifth slice).
- **Two answers corrected by Excel's save.** In a legacy array formula,
  `HLOOKUP`'s and `VLOOKUP`'s value sought and match kind take an array's
  first value, as in a legacy formula, where they lifted the lookup over it;
  and `INDEX`'s row and column of a reference take an array's first value in
  a legacy formula and a legacy array formula alike:
  `=SUM(INDEX(A1:A6,{1,2,3}))` is `INDEX(A1:A6,1)`, where it summed three
  picks. A dynamic formula alone lifts either (KERNEL.55).
- **Three answers corrected by Excel's second save.** `INDEX`'s row and
  column of an array take an array's first value in a legacy formula and a
  legacy array formula alike, as of a reference: `=SUM(INDEX({10,20,30},{1,3}))`
  is 10 where it was 40, and 40 in a dynamic formula. A legacy array formula
  holds its formula at every cell of its block: `ISFORMULA` of any of them is
  TRUE and `FORMULATEXT` the formula in braces, `{=A1:A3*10}`, as Excel's bar
  shows it at each, where they answered FALSE and `#N/A` past its first cell.
  And `A1#` of a block's first cell is the block, `=ROWS(B1#)` its rows, in the
  doors, where it was a function not computed, and of any other cell of the
  block `#REF!` (KERNEL.55).
- **The build stores three more kinds of formula as Excel 365 stores them
  typed**, legacy where it wrote them dynamic: `TYPE` of an array constant or
  of an array function's answer, `=TYPE({1,2})`; `INDEX` of one column or one
  row of a range at one number, `=INDEX(A1:A6,3)`; and `@` before an `INDEX` of
  a range, `=SINGLE(INDEX(A1:C3,0,1))`, written `=INDEX(A1:C3,0,1)`. No value
  moves; `FORMULATEXT` of a legacy `INDEX` is labelled, as it was, a text Excel
  may show with an `@` (KERNEL.55).
- **An engine computes a legacy array formula as Excel does.** A formula
  an engine's rows write with the word `array`, entered with Ctrl+Shift+Enter
  in Excel, is read as arrays, its cell holding its answer's first value, where
  an engine read it as a legacy formula meeting each range at its cell; and
  over a block, the range its `spill` row names, its answer is laid into every
  cell of the block as Excel lays one, read by a range, through `A1#`, by
  `ISFORMULA` and `FORMULATEXT`, and saved and loaded as a spill is. A write
  that changes part of a block is refused, as Excel refuses to change part of
  an array (`grid-write-block`); its formula written again with the word
  `array` keeps the block, and a write over the whole block gives it up
  (KERNEL.55, its fifth slice).
- **Functions at expand time.** `(defexpand (name parameter ...) form)`
  defines a function whose call computes a value while a source expands, as
  the expand-time primitives do, so that a list is filtered, counted or
  built by a helper with a name where a macro walked it by hand:

  ```lisp
  (defexpand (keep-big xs)
    (quote-if (null? xs)
      (quote ())
      (quote-if (>expand (car xs) 2)
        (cons (car xs) (keep-big (cdr xs)))
        (keep-big (cdr xs)))))
  (cell "S" "A1" (keep-big (quote (1 5 2 7))))
  ```

  writes `(cell "S" "A1" (5 7))`. A call computes wherever a primitive
  computes, at the top of a source, in a macro's template and in a
  primitive's argument, and its value is expanded again as any form is, so
  a function may answer the rows a macro writes, and `each` in its body
  gives the list of its results, so a map is a loop. `(let-expand ((name
  value) ...) form ...)` names values for its forms, each binding reading
  the ones before it. A call that is its function's value (its body, the
  branch a `quote-if` or `cond` chose, or a `let-expand`'s form) loops and
  nests nothing, so a function counting down from 4,999 stands on any stack;
  any other call nests at most 14 deep (`vla-function-depth`), and one value
  is worked out in at most 5,000 calls (`vla-function-fuel`). A refusal
  inside a working-out names the calls it stands in: `+expand: expected a
  number, got a list (computing (outer (a)) > (inner (a)))`. A word names
  one thing, so a function's name taken by a macro or a define, or by a
  second function, is refused by name, where a second macro replaces the
  first. A function takes no named pieces, since its arguments are values.
  The stepper shows a call the walk meets as one application and its value
  as the next. `Expander::define` takes a definition of either kind and
  answers whether the form was one; `expand::FUNCTION_DEPTH_LIMIT` and
  `expand::FUNCTION_FUEL` are the two limits (VLA.8).
- **A define's word is its form wherever a value is read.** A changed
  meaning: in an expand-time primitive's argument, a define's word now reads
  as its form, as it does where the walk places it, where it read as the
  word itself. After `(define stop State!B12)`, `(eq? stop (quote stop))`
  answers `false`, where it answered `true`. So does a call of a primitive
  or a function that a macro's parameter, a loop's name or a `let-expand`'s
  name hands to a primitive, which is computed where it is read, where the
  primitive read the call as a list: `(car x)`, `x` handed `(list 1 2)`,
  answers `1`, where it answered `list`. Every source of Frazaro's, Alonzo's
  and Buffet's expands to the same bytes (VLA.8).
- **The prelude's list library computes values.** `length`, `reverse`,
  `append`, `quote-map` and `quote-reduce` are functions now, and
  `quote-filter` is new: with `(defexpand (big? n) (>expand n 2))`,
  `(quote-filter big? (quote (1 5 2 7)))` is `(5 7)`. Each value is one an
  expand-time primitive reads, so `(+expand (length xs) 1)` is a number and
  `(append (reverse a) b)` joins the lists themselves; each walks its list
  calling itself as its whole value, so a list as long as 5,000 calls allow.
  For the lists each took, each answers as before. Three changes, flagged: a
  source's own definition of one of the six names, or of `length-onto`,
  `reverse-onto` or `quote-filter-onto`, is refused by name
  (`vla-defmacro-name-taken`, `vla-defexpand-name-taken`), where a macro of
  the name replaced the prelude's in silence; a call with the wrong count of
  arguments is refused as a function's, `function 'length' expects 1
  argument(s), got 2`; and the internal walks `append-reverse-onto`,
  `append-onto` and `quote-map-onto` are gone. `(doc length)` and apropos
  read a function's docstring as a macro's, apropos marking each line
  `(expand-time function)`, and `Expander::function_doc` answers it for the
  crate's users. A build's stamp names the prelude it was built with, so
  `rebuild` of a workbook built before, given this prelude, answers no and
  says why: build it again (VLA.8).
- **A macro is defined once.** A changed meaning: a second `defmacro` of a
  name is refused by name, `vla-defmacro-twice`, where it replaced the first
  in silence, everywhere the first was called, before it as after it. The
  prelude's macros are among them, so a source's own `when` is refused, and
  so are a phrasebook's and an include's: one compile, one meaning for each
  word, as a function's and a define's already had. The refusal names the
  first definition's line where it has one: `defmacro 'm': 'm' is defined
  already (vla line 1) - a word names one thing, and a value a door changes
  is a (parameter ...)`. No source of Frazaro's, Alonzo's or Buffet's defines
  a macro twice; Alonzo's size ladder, which defined `board-size` again after
  a source, moves to `parameter` at its next pin (VLA.11).
- **A value a door gives: `(parameter name form)`.** A define whose form a
  door that builds the source may replace: in the source it is a define, its
  word binding the forms after its own and read wherever a define's is, as a
  value too; a door gives its values as `(parameter name value)` forms apart
  from the source, each of its parameter's kind, a number for a number, a
  text for a text, a word for a word and a list for a list, and a value no
  parameter of the source declares is refused by name once the source has
  expanded. `parameter` joins the words a macro, a loop, a piece and a define
  may not take. A define's refusals name the form, so a parameter's say
  `parameter`, a define's reading as before. For the crates' users,
  `Expander::set_parameter`, `Expander::set_parameters`,
  `Expander::finish_parameters` and `expand::expand_text_given` are new
  (VLA.11).
- **A parameter is never a list's head.** A changed meaning: a macro's
  parameter or rest, a function's parameter, a loop's name or a
  `let-expand`'s name is replaced where it stands as a value, and one
  standing at a list's head is refused by name where it binds,
  `vla-name-at-a-head`, where it replaced the head too: `(defmacro (label
  name text) (name "S" "A1" text))`, which wrote the label's text as the
  row's kind, is refused when it is defined. A named piece's word at a head
  is the piece it spells, so `(rule "B2" (sheet sheet))` hands a piece on
  under its own word, and a macro calls itself by its own piece, where both
  were refused. A quote's datum is data, and there every word is replaced as
  before, a list's head too: `(quote (c blue))` writes `(red blue)` for `c`
  given `red`. No source of Frazaro's or Buffet's leans on a head, and of
  Alonzo's twelve cartridges Superposition alone, whose `neighbors` hands its
  list on by `(call-expand then ...)` at its next pin, the same bytes
  (VLA.11).
- **`(call-expand f argument ...)` calls what a word names.** `f` is read
  as a value, a word, and the call as if that word had been written at the
  head: a function's call or a primitive's computed, a macro's left for the
  expander, any other word's written as a list. `(defexpand (apply-to f x)
  (call-expand f x))` is how a function takes another; a call through it
  that is a function's value loops. The prelude's `quote-map`,
  `quote-reduce` and `quote-filter` call the function they are handed so, and
  now take a primitive's name too, `(quote-filter null? lists)` keeping the
  empty ones, where it was refused; `dotimes` builds its loop's binding by
  `list`. A build's stamp names the prelude it was built with, so `rebuild`
  of a workbook built before answers no and says why: build it again
  (VLA.11).
- **One of Excel's names reaches a formula by `ref` alone.** A changed
  meaning: a word `formula-expand` would write as one of Excel's defined
  names, `taxrate` or `Model!Local`, is refused by name,
  `vla-formula-word-free`, unless a `lambda` or a `let` around it binds it,
  where it was written as the name: `(ref "taxrate")` and `(ref "Model"
  "Local")` write the names, and the refusal says which to write. A function's
  name at a head and `funcall`'s function by name pass. The refusal waits
  until the form of the source has expanded, so a define's word read in its
  own form keeps its own refusal. No formula of Alonzo's twelve cartridges or
  of Buffet's game writes one (VLA.11).
- **A formula's own names are never the expander's words.** A changed
  meaning: a `lambda`'s parameter or a `let`'s name spelled as a define's
  word, a parameter's or `self` is refused where the expander meets it,
  `vla-formula-name-taken`, where the define's form replaced it: `(define x
  5)` then `(formula-expand (let x 1 (+ x 1)))` wrote `=LET(5,1,5+1)`, and
  `(lambda (self) 1)` wrote `LAMBDA(self,1)` (VLA.11).
- **An engine empties a cell.** `(empty "<sheet>" "<cell or range>")`, a row
  an engine's write takes beside `cell` and `formula`, gives each cell of its
  range back to no value, as Excel's `ClearContents` does: a formula reading
  it reads a cell never written, `=A1+1` 1 where the text of no characters a
  `cell` row writes for a person's Delete is `#VALUE!`; its formula is given up
  as a value written over it gives one up, a fill's next cell its first; and
  its format and its conditional formats stay, a rule of a blank lighting it.
  A spill's anchor emptied takes its spill at the write; a cell a spill fills
  holds nothing of its own and is left, as Excel leaves it; part of a legacy
  array formula's block is refused, as a `cell` row's is (`grid-write-block`),
  and a twin's cell (`grid-write-last`). The sheet's extent shrinks at the
  write where an emptied cell stood on its edge, as Excel's used range does,
  its store over the new extent in place, so that a database's whole column
  counts the records Excel's full recalculation counts and a formula reading
  the extent itself computes again at the next frame. Its twin's cell is lost
  in place, so that the frame after an emptying computes what reads the cell,
  where a value lost from a twin makes the next frame compute every cell
  (KERNEL.46).
- **A cell keeps a format and no value.** An engine's grid, values and fills
  print a cell its write emptied as its `style` row alone, as Excel's save
  writes such a cell, its style alone; and a load takes a `style` row over a
  cell no earlier row wrote as that cell's format, where it refused the row
  (`grid-cell-unwritten`, which a `sentence` row's cell still meets), its sheet
  made as a `cell` row makes one, and a `style` row at a cell a spill fills,
  which it set aside, so that a styled blocker emptied keeps its format under
  the value that flows into it. A sheet's extent holds a cell of a format alone,
  as Excel's used range does. A door's workbook holds no such cell yet, and a
  door's view of the rows drops its format (KERNEL.46).
- **A plane draws an emptied cell as an empty one.** A plane an engine keeps
  for a sheet it draws drew a cell a spill emptied 255, as a cell holding a
  text, where a plane walked from the cells drew 0; it draws 0 (KERNEL.46).
- **The prelude is defined once, not at every compile.** The add-in
  tokenized, parsed and defined `prelude.vla`'s 45 macros and functions again
  at every Check, Compile and translation; it defines them once while the
  file's text stays the same and hands each compile its own table of them, so
  that a Check of the English phrasebook as a program, its 1,445 rows, takes
  883 ms where it took 988: its vocabulary 672 ms where 754, its translation
  211 where 234. The file is still read at every compile, so an
  edit of `prelude.vla` takes effect at the next one, as before; every
  compiled program, refusal and line number is the same to the byte
  (P-PRELUDE).
- **For the crates' users**, each addition to a list that may grow:
  `ErrorKind::Spill`, `sheet::Content::ArrayBlock` and
  `sheet::Content::DynamicSpill`, `calc::Param::Forced`, `rows::Record::Spill`,
  the provided methods `rows::Sink::array_ref`, `rows::Sink::merged`,
  `rows::Sink::spilled`, `calc::Env::spilled`, `calc::Values::spill` and
  `calc::Values::spills`, and `Calc::cells`; and `Calc::computed` and
  `Calc::formula` answer a block's cell and a spilled cell, where they
  answered `None`. A dynamic formula read from an xlsx file whose `ref`
  holds more than its cell is a `DynamicSpill`, holding that extent, where it
  was a `DynamicFormula`. A reader tells a sink an array formula's kind and
  range, `Sink::array` and `Sink::array_ref`, right after its `formula` row,
  where it told them after the row's `refers` rows, and a cell an array
  formula's range fills past its anchor by `Sink::spilled`, which a sink that
  does not say otherwise takes as the `cell` row it was. And
  `calc::stored::stored`, new, answers how Excel 365 stores a formula's text
  typed: whether as a dynamic-array formula, and the text it stores.
  `machine::WRITE_ROWS`, the rows `grid-row-unknown` lists for a write, names
  `empty`; and a load's `style` row over a sheet's twin is `grid-write-last`, as
  a `cell` row's is, where it was `grid-cell-unwritten` (KERNEL.46).

## 0.14.0

### What changed

- **Functions written in formulas.** `LET` binds a name within a formula and
  `LAMBDA` makes a function of named parameters, called where it is written
  (`=LAMBDA(x,x+1)(5)`), bound by `LET` and called by its name
  (`=LET(f,LAMBDA(x,x*x),f(3)+f(4))`), handed to `MAP`, `REDUCE`, `SCAN`,
  `BYROW`, `BYCOL` or `MAKEARRAY`, or held by a defined name and called by it
  from any formula, as Excel's Name Manager holds one. `ISOMITTED` tells an
  argument left out. A name stands for its expression, substituted where it
  is read, so a formula written with `LET` computes what the same formula
  written out computes. Every `LET`, and every call of a named function that
  does not call itself in a fill of sixteen cells or more, is written into the
  formula when an engine loads it, so that a function costs what the formula
  it stands for costs: the same plan, the same program, the same frame. A
  call elsewhere keeps its function's body once, a program of its own (see
  below). A function that calls itself,
  by its name or through a parameter, runs as calls, each counted, to a depth
  of 4,096 and a million calls a cell, `#NUM!` past either as Excel answers a
  recursion too deep; a call too deep for the stack is computed on a stack of
  the language's own, so the depth is the same in every build and on every
  host. A formula whose value is a function's is `#CALC!`, as Excel answers a
  `LAMBDA` in a cell that does not call it; a function's value where one
  value is wanted, a defined name holding a number called, and a
  `MAKEARRAY` count that is not a whole number are `#VALUE!`; a reference
  called, a name's or a local's, is `#REF!`; and the information functions
  read a function as a kind of its own, `ISERROR(SQ)` FALSE and
  `ISNONTEXT(SQ)` TRUE, as Excel 365's saves of the fixture answer them. A
  formula calling in place what a call answers is written dynamic, the one
  kind Excel reads it in. A file holds a name `LET` or `LAMBDA` binds as
  Excel does, under `_xlpm.`, in a cell, a rule and a defined name; a defined
  name's text is read without the file's prefixes, as a cell's formula is.
  `frazaro calc` computes all of it, and an engine's load no longer refuses
  `LET` (KERNEL.29, its first slice).

- **A part a formula repeats is computed once.** Where a part of a formula
  stands in an `IF`'s condition and again in its branches, as a `LET`'s name
  read there does, each cell computes it once and reads it again where it
  stands, in a fill and in a cell alone:
  `LET(x,h,IF(x>0.5,x,IF(x>0.25,x*2,-x)))` over a fill of 100,000 cells
  takes half the time it did. A named function filled plans as its formula
  written out, which a test holds, and costs what it costs, which the
  recalculation floors hold: an adder of 4,096 bits whose
  sums and carries call `SUMBIT` and `CARRYBIT` beside the same adder written
  out, each one's frames within 15% of the other's, where Excel 365 takes
  4.6 times as long through the names (KERNEL.29, its second slice).

- **A grid's names, viewed and written.** An engine's `names` view prints
  each defined name the grid holds as the `name` row a load reads, so that a
  save of a grid's sheets and its names loads the grid it printed, its names
  among it. A write takes a `name` row, defining a name or replacing its
  text: every formula reading the name, directly or through another name, is
  planned again and computed at the next frame, as a load of the written grid
  would plan and compute it, the formulas that read no such name left alone.
  A text the name holds already writes nothing, and a name that would leave
  the grid unable to compute, a cell reading itself through it or a function
  calling one no library holds, is refused as a load refuses it and changes
  nothing (KERNEL.29, its third slice).

- **A room of cells as a function.** A `function` row,
  `(function "SUMMA" "VIII SUMMA" "A3:A5" "J3")`, makes the cells of a sheet
  between some inputs and an output a function a formula calls,
  `=SUMMA(1,0,1)`: the inputs are its parameters, row by row; the output is
  what it answers, a cell, or a range answered as an array that a call picks
  from with `INDEX`; and every formula cell the output reaches is written
  into the `LAMBDA` a person would write from the room, so that a call
  computes what the room would compute at the call's arguments, as fast as
  the `LAMBDA` written by hand. A write takes a `function` row as it takes a
  `name` row, and a write that changes a formula of the room compiles the
  function again, every call of it computed again at the next frame; a write
  of values alone, the room's own switches among them, moves no call. A body
  no `LAMBDA` writes, a range read over the inputs among it, answers
  `#CALC!` at every call, and the census says why. The `names` view prints
  each function's row after the names. A function and a name are called
  alike, so a grid holds no function and name of the same name, and a
  function's room is a sheet the grid holds: each is refused by name
  (`grid-name-taken`, `grid-function-sheet`). A workbook holds no function
  of cells, so a grid lent as one (`Machine::workbook`) holds the calls and
  not the functions they call (KERNEL.29, its third slice).

- **A function's body planned once.** A call of a named function, a room's
  among them, in a formula of fewer than sixteen cells, a call at a place of
  its own above all, is kept a call: the function's body is held once, a
  program of its own that each call runs, its parameters and each of its
  `LET`'s names a register, so that a chain of gates of any length runs as
  fast as a short one. A call is followed as the formula written out would
  be, through the cells its function reads, a recursion's among them, so
  that a call is computed when what it reads changes and never every frame,
  and a load plans it as quickly as any formula. 8,192 calls of a chain of
  24 gates, each at a place of its own, hold 12.7 MB where they held 173 MB,
  load in 78 ms where they took 1.8 s, and compute in 2.5 ms where they took
  112 ms. A function that calls a function it is handed, `TWICE` of
  `=TWICE(SQ,3)`, is written into the formula wherever it is called, as it
  was, so that what it is handed is reduced where the call stands; and a call
  of a function some sheet scopes is computed every frame, as it was
  (KERNEL.29, its third slice).

- **A loop names an entry's parts.** A list of names where a loop's name
  stands, `(each ((address value) entries) (cell sheet address value))`,
  binds each name to its part of the entry, and `each-index` takes the same
  beside its count, `(each-index (index (color name) entries 0) ...)`, so
  that a macro reads an entry's parts by what they are and never as `(car
  (cdr entry))`. An entry of another size is refused by name, the entry
  shown: `each: the names (address value) read each entry as a list of 2, a
  part for each name, and the entry ("A1") is a list of 1`. A loop of one
  name writes what it wrote (VLA.16).
- **A function called where it is written.** `(funcall f a ...)` in the
  formula syntax calls what `f` answers with its arguments, as Lisp's
  `funcall` does: `(funcall (if c SQ PLUS1) 5)` writes `=IF(c,SQ,PLUS1)(5)`,
  `(funcall (lambda (x) (+ x 1)) 5)` writes `=LAMBDA(x,x+1)(5)`, and a name
  is called by its name, as `(f a)` is written. Anything no formula calls, an
  operator, a number or a reference, is refused by name, and so is what
  `IFERROR` answers, which Excel calls nothing in place of: bind it with `let`
  and call the name. The reader reads a call in place back as a `funcall`,
  where it refused one (VLA.17).
- **A raw string.** `#"…"#` writes a text as it stands, with no escape:
  `#"say "hi" from C:\temp\"#` is the text `say "hi" from C:\temp\`. It
  closes at the first quote followed by as many `#` as opened it, so a text
  that holds a quote and a `#` takes more of them, `##"…"##`. A line break
  inside one reads as a line feed, whatever the file's line ends. It is the
  same string as its escaped spelling wherever a string stands, and the
  printer still writes every string escaped. A raw string that never closes
  is refused by name, and so is a word that begins with `#`, which the
  reader keeps for the raw string's opener: such a word read as a word
  before, and nothing in Frazaro, Alonzo or Buffet wrote one. An error is
  still written `(error "#N/A")`. `vla_lang::reader::list_heads` gives each
  list's head as the reader reads it, and the phrasebook loader's `requires-`
  and `raw` checks read a phrasebook through it, raw strings included
  (VLA.18).
- **A run reads each row's own cell of a column it holds.** A formula
  filled over rows that holds its column and not its row, `$A5`, reads each
  row's own cell wherever an engine computes the fill's cells together. A
  run of them carried from one level of the plan into the next could leave
  a row and come back to it, and its cells of the other row then read the
  first row's cell, so that a row's own text, error or number went unread:
  a chain along row 2 and `C3:H4` reading it three columns right answered
  -0.02 in row 4, whose cells read a text by `$A6` and each alone answer
  `#VALUE!`, the run having read row 3's `$A5` for them. An engine answered
  so from 0.9.2, and only where it computes a fill's cells together, a
  formula no program holds or sixteen cells or more at once; `frazaro
  calc`, which computes each cell alone, never did, and no frame of Alonzo's
  games or of Buffet met it (KERNEL.73).

## 0.13.0

### What changed

- **Named pieces with defaults.** A macro can take options its caller names,
  where every parameter was read by its place. A list in the signature, after
  the positional parameters, declares one: `(defmacro (rule range (sheet
  "Screen") (text "=1")) (formula sheet range text))`. `(rule "B2:K11")` takes
  both defaults, and `(rule "B2:K11" (text "=2") (sheet "Tower"))` writes
  `(formula "Tower" "B2:K11" "=2")`, as does the same call in the other order,
  since the pieces are bound in the order the signature declares them. `(sheet)`,
  the word alone, is a piece the call must give. A default may name the
  parameters declared before it: after `(top 1)`, `(bottom top)` is whatever
  `top` is, given or left out. A default is filled in at each call that leaves
  its piece out and expands with the rest of what the call wrote, so a macro in
  it fires there and a word of `define` reads what the call's form sees.
  Refused by name at the definition, each naming the macro: a declaration
  other than `(word)` or `(word default)`, a parameter after a piece, a rest
  parameter beside a piece, a piece spelled as an expand-time name, and a default
  naming its own word or a later piece's. Refused by name at the call, each with
  the call's line where its author wrote it: an argument after the positional
  ones that is none of the pieces, the refusal listing them; a piece holding other
  than one form; a piece given twice; a piece with no default left out; and a
  positional argument written as one of the pieces, which is a list headed by
  a piece's word, so a macro with a piece `sheet` takes no positional argument
  written `(sheet ...)`. Too few positional arguments for a macro with pieces are
  counted as a macro with a rest counts them. A macro with no piece reads as
  it did. Alonzo's kit's `put`, rewritten over four pieces in a scratch copy,
  its three calls in more than one order, left all eleven cartridges byte for
  byte.

- **A macro that declares one word twice is refused.** `(defmacro (m a a) ...)`,
  positional, piece or rest, compared without case, is refused at the definition.
  The add-in raised a raw error at the call, and `vla-lang` bound the last. No
  macro in this repository's sources, the phrasebooks, Alonzo's cartridges or
  Buffet declares one.

- **`vla-lang`'s `Macro` gains `pieces`, each a `Piece`, and both are
  `#[non_exhaustive]`.** Code that reads a macro's fields is unchanged. Code that
  builds a `Macro` or takes one apart by a pattern breaks here, once, and at no
  later field; nothing in this repository or Alonzo does either. So this release
  is 0.13.0.

- **The place a verb writes, as a word.** A row over a range is one formula
  written as its first cell reads, and a rule read its neighbors by arithmetic
  done by hand against that cell. The word `self` now names it. A verb binds it
  and whatever stands inside the verb reads it:

  ```lisp
  (defmacro (rule sheet range expression)
    "one formula row, self its range's first cell"
    (bind-expand ((self (ref sheet (first-cell-expand (ref sheet range)))))
      (formula sheet range (formula-expand expression))))

  (defmacro (running event)
    "its own last value plus an event"
    (+ (last self) event))

  (rule "Tally" "B1:E10" (running Input!B16))
  ```

  The last form writes `(formula "Tally" "B1:E10" "=Tally.last!B1+Input!B16")`.
  `(bind-expand ((self reference)) form ...)` binds the word to one cell on a sheet
  for every form the expander meets in its body: the cell computed first, under any
  binding outside it, the body expanded whole inside the binding, an inner binding
  hiding an outer, and two verbs beside each other each keeping their own, in
  either order. The expander reads the word where it stands as a value, as a word of
  `define`, a macro's result among those places; a macro's expansion stays a function
  of its template and its arguments. So a verb that writes one row can be an
  expression over `self` with `rule` around it, and such expressions compose. A verb
  inside another's expression stays refused by name, and the refusal now says where
  such a verb goes.

- **A reference moved at expand time.** `(offset-expand reference rows columns)`
  and `(offset-expand reference rows columns height width)` are Excel's `OFFSET`
  while the macro expands, in its argument order, answering a reference that `last`,
  the marks and a reference's parts all read: `(offset-expand Screen!B2 -1 -1 3 3)`
  writes `Screen!A1:C3`, and a range with no size keeps its own. Refused by name: a
  row or a column past the sheet, a whole column or row, a size under 1, and a number
  that is not whole. It takes any reference, `self` or a word of `define`, which
  the expand-time primitives cannot.

- **`self`, `bind-expand` and `offset-expand` are taken, and a few things read
  differently.** A macro, a loop's name, a named piece and a define may not take those
  three words. A call of `bind-expand` or `offset-expand` as a program's own now reads
  as the form. `(formula-expand self)` with no binding around it, which wrote Excel's
  name `self`, is refused by name, a `lambda`'s parameter so named among them, and
  `(ref "self")` writes that name; `sheet-expand`, `range-expand`, `first-cell-expand`
  and `last` refuse the word in the same words. `&expand`, `characters-expand`,
  `row-expand`, `column-expand` and `symbol` refuse the bare word, bound or free, where
  each read it as its text. Everywhere else the word is what it was: a sentence's or a
  program's variable named `self` compiles as it did, and a macro's positional parameter
  of the word hides it. No source in this repository, Alonzo's cartridges or Buffet holds
  any of these.

- **The stepper steps through a formula.** `VlaExpandStep` refused, or wrote a macro's
  call as a function's, on any frame that left a macro unfired inside `formula-expand`,
  `sheet-expand`, `range-expand` or `first-cell-expand`, so it could not step through a
  verb. Each now stands as written, its argument expanded as far as the frame reached, and
  computes on a later frame. The fixpoint and every count are unchanged.

- **A style row over a range holds its rectangle.** A `style` row naming a
  range, `(style "Field" "A1:SR512" 13)`, is held as its rectangle and its
  format, where it held an entry for each of its cells; a row of the same
  format over cells an earlier row styled adds only the rectangles it
  leaves, and a cell taken out of a draft cuts its rectangle into at most
  four and gives its format up, as before. The range's cells are found
  written by counting what the rows wrote of it, never cell by cell. One row
  over the large board's Field of 262,144 cells held 6.9 MB more after two
  frames and 15.2 MB more at its peak; it now holds 520 bytes more at each,
  and the rows read in 0.1 ms where they took 44. Every reader sees the
  format it saw at every cell: the record still prints a `style` row a cell,
  and the two refusals, a cell no row before it wrote and a cell a row gave
  another format, name the cell and the line they named. A sheet with no
  format holds 16 bytes less, and so does every sheet's twin (KERNEL.67).

- **A format that says only what it says.** A format row may now be its groups
  alone, `(format 64 (fill "FFE699") (font "800020"))`, where every format row
  spelled a fill, a number format and a wrap. Three groups join the font, the
  alignment and the border: `(fill "<RRGGBB>")` or `(fill none)`, `(number
  general)`, `(number text)` or `(number "<code>")`, and `(wrap wrap)` or
  `(wrap nowrap)`. A look of such a format draws the cell's own for whatever it
  leaves unsaid, so that a look colors a text over whatever fill a cell has and
  keeps its number format and wrap; a `text` row draws under the look's code
  where it says a number format and under the cell's own where it does not. As
  a cell's own format, what it leaves unsaid draws as the default. A format that
  spells the three prints and draws as it did, and `Style::partial`, `say_fill`,
  `say_number` and `say_wrap` build one (KERNEL.58's first slice).

- **A font's family, underline and strike.** A font says them, words of its
  group after its color: `underline`, `double-underline`, `accounting-underline`,
  `double-accounting-underline` or `not-underline`; `strike` or `not-strike`; and
  `(family "Consolas" mono)`, a name of 1 to 31 characters and the generic that
  draws where a machine lacks it, `serif`, `sans`, `mono`, `script` or
  `decorative`. The writer writes them where Excel writes them, and `reflect
  --looks` reads them from a package and from an OpenDocument file, where it
  counted them as looks of no word. A `Style` is 64 bytes where 56, a pointer to
  its family, its `Font` still `Copy`, and `font_element_of` writes a format's
  font with its family (KERNEL.58's second slice).

- **A conditional format.** A sheet holds a rule as a row of its own,
  `(conditional "Board" 1 "B2:J10" "=Lit!A1=1" 64)`: its priority, the lowest first;
  the cells it answers for, a rectangle or several; its test, a formula or `(cell
  greater "=5")`, a cell's value against one bound or two; the format it draws, or
  `none`; and `stop`, which ends every later rule over the cell. A machine computes
  each answer as it computes a formula and prints what applies at each cell, `(lit
  "Board" "B2" 1 3)`, so that a highlight is declared where a sheet of flags and a
  look stood in for one. A rule moves no value: nothing can read its answer, and a
  grid's values at every frame are what they are without it. A window's changes name
  a cell a rule's answer moved, `Machine::changed` and `changed_on` count it on the
  rule's own sheet, and a grid viewed whole and loaded again views the same.
  `Machine::sheets`, `loaded` and `formulas` keep the rows' own counts, and a step's
  `of` holds the rules' cells, which are work a frame does. A formula moves from the
  top left of the rectangle around its rectangles, as Excel moves one, and is true
  as `IF` reads it. A range bringing the cells rules answer for past 1,048,576 is
  planned no further than its sheet's extent, following it as writes grow it, and what
  still passes the room is refused by name (`grid-rule-cells`), so that rules over whole
  columns cost what their sheets hold. A grid holding no rule plans, steps and prints as
  it did. A record viewed with no machine prints a rule's row and no answer. `Sheet` gains the rules, 8
  bytes a sheet, and is `#[non_exhaustive]`, so a sheet is made by `Sheet::new`; `Record`
  gains `Conditional` and `Lit`; the rule is `vla_lang::rule` (KERNEL.58's third slice).

- **A conditional format through a file.** `frazaro reflect --looks` prints a package's
  conditional formats as rows, where it counted them as left out, each with the format
  it names, so that a workbook's highlights load with it. Each kind holding a formula of
  its own is that formula. A rule whose formula a load would refuse, one calling a
  function the language does not compute as a date rule's `TODAY` does, is left out,
  counted and said, so that one rule does not keep a workbook out; a load still refuses
  that row written by hand, as it refuses that call in a cell.
  `--counts` gains `not-computed` and `rule-cells`, the cells the rules answer for. The
  writer writes a sheet's rules: each format a rule names as the differential format it
  is, saying what it says and no more, and a rule reading another sheet in the sheet's
  extension, as Excel's save writes one. What Excel does not draw of a rule's format, a
  font's family and a vertical alignment, and a rule no file can spell, a sheet's last
  frame or another workbook, it leaves out, and the new `ooxml::rules_left_out` names
  them for a door to say. A workbook holding no rule writes what it wrote, byte for
  byte. `Render` gains `dxf_base` and `rules`, takes a lifetime and is
  `#[non_exhaustive]`, and `LooksStats` gains `not_computed` and `rule_cells`;
  `Operator` gains `excel` and `from_excel`, and `Rule` gains `cells` and `computable`
  (KERNEL.58's fourth slice). An `.ods` file's rules are the same rows: LibreOffice's
  own elements where a sheet holds any, else the conditions on its cell styles, each
  over the cells naming its style, as Excel's save writes them. A cell of such a file
  takes the first true condition's style and no other, so each of its rows stops, where
  a package's goes on unless it says (the fifth slice). And a LibreOffice file's error
  value reads by its name, where `reflect` read it as an error of no name, which a load
  refused.

- **The kinds no formula says.** A color scale, a data bar, a set of icons, a top or bottom
  value, an average, a duplicate and a value alone are rows of words of their own,
  `(color-scale (min) (percentile 50) (max) "F8696B" "FFEB84" "63BE7B")`, `(top 10 percent)`,
  from a package and an `.ods` file alike, and the writer writes them, so that a workbook keeps
  them. The language does not compute them: a load takes each and plans nothing, it draws nothing
  and stops nothing, and the note says how many, `--counts` under `undrawn-rules`. What a bar's
  extension adds is counted under `unheld`, and a rule only the extension holds is left out, under
  `not-computed`. `vla_lang::rule` gains `Uncomputed`, `Stop` and `StopKind`, `Test` gains
  `Uncomputed`, and `LooksStats` `undrawn_rules` (KERNEL.58's seventh slice).

- **A merged range.** A sheet holds a merge as a row of its own, `(merge "Report" "C6:E6")`,
  printed in every record of its sheet after its rules. `frazaro reflect --looks` prints a
  workbook's merged ranges where it counted them as left out, from a package and an `.ods` file
  alike, and a workbook the core writes keeps them. A merge moves no value: a cell it covers holds
  what its rows wrote, and a formula reads it as it stands. Each of its cells prints the rules true
  at its first, as Excel draws them, whichever cells a window shows, and where a sheet's merged cells
  by its rules pass 1,048,576 at its first alone; drawing the range as one is a page's. Two
  overlapping are refused by name (`grid-merge-overlap`). `Sheet` gains `merges` and
  `put_merge`, `vla_lang::sheet::Merges` is new, and `Record` gains `Merge` (KERNEL.58's sixth
  slice).

- **`ADDRESS` computes.** A cell's address as a text from its row and its column:
  `=ADDRESS(3,2)` is `$B$3`, `=ADDRESS(3,2,4)` is `B3` and
  `=ADDRESS(3,2,4,TRUE,"My Sheet")` is `'My Sheet'!B3`. A cartridge's load refused
  the name; it now computes in the language, so that a game's hint can say `E2` and
  a Write sheet row can name its target by numbers. An array given lifts it, and
  `a1` FALSE shows `(not-computed "an address in R1C1")`. A sheet's name is quoted
  as Excel's `ADDRESS` quotes it, which is not as a reference has been: `TRUE`, `.x`
  and `R2D2` are quoted, `a?b` and `R0` are not, the empty text writes `!A1`, and a
  name past 255 units is `#VALUE!`. Excel 365's own save holds 538 formulas: 403
  agree, none differs, and 135 are labelled, among them a name holding a character
  beyond ASCII that is no letter, which Excel quotes by a table of its own, and an
  answer past 258 characters (KERNEL.60).

- **`TRUE()` and `FALSE()` compute.** Each is the value its literal is. A cell of
  Excel's calling either, and every boolean in a LibreOffice file's formula, which
  OpenFormula has no other way to write, kept a whole workbook out of a load
  (KERNEL.58's *Found* 14).

- **`BITAND`, `BITOR` and `BITXOR` compute.** A number's bits by one call:
  `=BITAND(13,25)` is 9, `=BITOR(23,10)` 31 and `=BITXOR(5,3)` 6, over whole numbers
  from 0 to 2^48-1. A cartridge's load refused the three names; they now compute in
  the language, so that a game's marks read as a mask by one call where it wrote
  `MOD(INT(x/2^k),2)`. Anything else is `#NUM!`, exactly, on all three, as Excel
  answers where two of its pages do not say: `=BITOR(0.1*3*10,0)` is `#NUM!`, a double
  holding that product a little above 3. An argument left out reads 0, an array
  given lifts them, and a legacy formula meets a range at its cell. Excel 365's own
  save holds 895 formulas: 893 agree, none differs, and two are a text Excel shows
  with an `@` (KERNEL.71).

- **The information functions.** `ISNUMBER`, `ISBLANK`, `ISTEXT`, `ISNONTEXT`,
  `ISLOGICAL`, `ISERR`, `ISREF`, `ISEVEN`, `ISODD`, `ERROR.TYPE`, `TYPE` and `NA`
  compute in `vla-lang`, so that a cartridge can ask what a cell holds where a
  load refused each by name, and a verdict can name an error's kind. `ROUND` and
  `IFS` move down from `frazaro-core` with them, so that a door computes nothing an
  engine refuses, and `excel::library()` is the language's library. Each edge is
  Excel 365's own save of 787 formulas: `ISEVEN` of a range is `#VALUE!` even at its
  own row, `TYPE` of an array of one is 64, `ISREF(+A1)` is false, and `ERROR.TYPE`
  of `#CALC!` is 14. One answer moves: `INDEX` of an error where its array stands
  answers that error, where past its one place it answered `#REF!` (KERNEL.68).

- **A number too long for Excel's reading of a file.** The build wrote a cached
  number in full, the 301 digits of `1E+300`, and Excel's opening repaired the
  cell. A number whose digits pass 21 characters is written with an exponent, as
  Excel writes one, reading back to the same bits (KERNEL.68).

- **A formula written between frames costs what it reaches.** The frame after a
  write that changes a formula computes the written cells and the cells reading
  them, by value or by text, where it computed every cell: over Naught's 1,804
  formulas 1.20 ms becomes 0.05, and over the large board's 798,732 29.8 ms becomes
  0.003. The write itself keeps no copy of the plan for a refusal, which now makes
  the plan again: over Naught 1.26 ms becomes 0.68, and over a netlist of 20,511
  formulas 56.8 ms becomes 36.9, the rest of a write being the plan. A host that wrote
  a formula to force a whole frame calls `Machine::whole_next`, new here, which asks
  for one (KERNEL.69).

- **A row's word for a dynamic formula.** `(formula "S" "A1" "=MAX(COLUMN(A2:L2))"
  dynamic)` reads its text as Excel 365 reads it typed: 12, where the row without the
  word, a legacy formula, is 1. A host writes it for what a person types; a row without
  it reads as it did, and no cartridge moves. It is one cell's: a range is refused by
  name (`grid-dynamic-range`). An answer of many values is labelled `(not-computed "a
  spill")` at its cell, and `=A2:L2` takes that name too, where it named its range. A
  machine's `grid` and `fills` records print the word, so that a save keeps it; a
  door's record stays the file's own text. The spills themselves are `KERNEL.55`'s
  (KERNEL.70).

- **A save stays small, and loading it costs what the grid holds.** Superposition's
  board saved in 29.7 MB and peaked at 527 MB to read back, against the 10.6 MB it
  holds; it now saves in 2.4 MB and reads back in about 50 ms at 10.6 MB. Life at 1,280
  by 800, 27.8 MB and 485 MB, is 2.05 MB and 18.8 MB; Sand, 4.8 MB, is 54 KB; Buffet's
  game, 192 KB, is 117 KB. `fills`, what a save prints, keeps its name and its window
  and changes its shape: each sheet's record names that sheet alone, where every record
  named every sheet and twin, the square of them; a `cell` row and a `style` row stand
  over each rectangle of a value and of a format, after the rows they need; a `value`
  row takes a range, `(value "S" "A1:D1" 1 2 3 4)` each cell's in its order, or
  `(value "S" "A1:Z40" 0)` one every cell's; and no `text` row is printed, which the
  load skips and a code makes again. `grid`, `values` and `changes` do not move, and no
  host reads `fills`. A save printed by an older version still loads, and is printed
  in the new shape at its next save; a save printed now reads on no older one. A
  `Machine::load` reads one form at a time, so that every load's peak falls, a save or
  no: a door-built Life of 63,000 formulas 284 MB to 54. `reader::each_form` reads a
  text's forms so, refusing what `read_forms` refuses before the first; `EachForm::heads`
  finds a form by its head without making one; and `machine::read_rows_each` takes them,
  for an engine that reads its rows itself. No signature moved. Compression is a host's:
  gzip takes a new save 4 to 14 times more, and does nothing for a load (KERNEL.72).

## 0.12.0

### What changed

- **A loop at expand time.** A macro can now write a form for each element
  of a list, where it had to walk the list by recursing on its `cdr`.
  `(each (entry entries) (cell sheet (car entry) (car (cdr entry))))` writes
  one `cell` row for each entry: its forms are a template, substituted once
  for each element with `entry` bound to it, beside the macro's own
  parameters, so `(car entry)` reads the entry. `(each-index (row text texts
  2) ...)` binds a count beside the element, from the start the binding
  names, its fourth item and a whole number, up by one, so that a label
  goes in its row with no arithmetic. A loop that stands alone, a macro's
  whole template or a form of a source, writes its results as one `begin`;
  a loop that is an element of a list has its results spliced into the
  list, so `(+ (each (c cells) c))` is a sum and works inside
  `formula-expand`; and where a primitive or an unquote reads a loop, it is
  the list of its results, so a loop may walk another's. A loop costs its
  list's length: the kit's `cells` walker took 139 ms over 2,000 entries in
  `vla-lang` and 12.9 s in the add-in, and stopped at the 2,500th, refused
  as more than 5,000 applications in one chain; written as a loop it takes
  5 ms over 2,000 entries in `vla-lang` and 0.4 s in the add-in, and 24 ms
  and 2.8 s over 10,000, in one application. A loop is refused by name when its binding
  is not `(name list)` or `(index name list start)` with a form after it,
  when a name it binds is an expand-time name or one the template already
  binds (the macro's parameter, its rest, an enclosing loop's name), when
  its list is an atom, and when its list is written as a macro's call,
  which is never expanded where a list is walked.

- **A piece found by its head.** `(assoc-expand head entries)` answers the
  first entry of a list whose head is `head`, or the empty list, as
  Scheme's `assoc` does: a symbol compared by its text without case, a text
  exactly, a list by its structure. So a verb can take named pieces in any
  order, `(put "A2" (value 1) (sheet "Tower"))`, and read one by
  `(car (cdr (assoc-expand sheet pieces)))`. An entry that is no list with a
  head is refused by name.

- **`each`, `each-index` and `assoc-expand` are reserved names**, so a
  macro of one of those names is refused, as a macro named `car` is. None
  was defined in this repository's sources, the phrasebooks, Alonzo's
  cartridges or Buffet.

- **A macro whose last form is an atom keeps the forms before it.**
  `(defmacro (logged x) (debug-print 1) x)` expanded `(logged y)` to `y`
  alone, its other forms dropped; it now expands to `(begin (debug-print 1)
  y)`. No program in the corpus, the phrasebooks or the cartridges met it,
  and every compiled golden stands as it was.

- **A name at expand time.** `(define stop State!B12)` gives a form a word,
  so that a source says `stop` where it meant that cell: in every form of
  the source after the define's own, the expander puts the form where the
  word stands as a value, so `(formula-expand (if (= stop 1) 1 0))` writes
  `=IF(State!B12=1,1,0)`. A define writes nothing where it stands and is
  gone once the source has expanded, so no workbook, record or formula ever
  meets the word. A macro may write defines, so one list can give a sheet's
  labels and their words together. The word is never replaced at a list's
  head, inside a quote or a text, or in an expand-time primitive's
  argument, and a macro's parameter of the same word hides it. A define may
  name another, and its form expands where the word stands. Refused by
  name: a define that is not `(define name form)`; a word that is a
  reference (`B12`, `A:A`, `Sheet1!x`, `R1C1`), a number, a truth value, a
  keyword, a form of the language, an expand-time name, a form of the
  formula syntax's own (`error`, `ref`, `last`), a macro's name or a word
  defined already; a define inside another form or a formula; a word used
  in the very form that defines it, where it is not yet bound; and words
  that stand for one another in a ring.

- **A reference's twin in the formula syntax.** `(last Input!B13)` writes
  `Input.last!B13`, the same cells on the sheet the language's machine keeps
  the last frame's values in, its sheet quoted where it must be (`(last
  (ref "Q1 Data" "A1"))` writes `'Q1 Data.last'!A1`), and `(last stop)`
  takes a defined word. A reference with no sheet, a twin's twin and a name
  are refused by name, and the formula reader now refuses a call named
  `LAST`, as it refuses `REF`, since the writer never writes one.

- **A reference's two parts.** `(sheet-expand reference)` and
  `(range-expand reference)` give the sheet and the cell or range of one
  reference on a sheet as texts, the two `ref` takes, their argument
  expanded first, so that a macro writes a row at a word: `(formula
  (sheet-expand stop) (range-expand stop) ...)` is a row at `State!B12`.

- **`define`, `sheet-expand` and `range-expand` are reserved names**, so a
  macro of one of those names is refused. None was defined in this
  repository's sources, the phrasebooks, Alonzo's cartridges or Buffet.

- **A macro whose last form is a quote, a formula or a primitive keeps the
  forms before it.** `(defmacro (m) (debug-print 1) (quote (a b)))`
  expanded `(m)` to `(quote (a b))` alone, the `debug-print` dropped, and
  likewise with a `formula-expand` or an expand-time primitive's call last;
  each now keeps the forms before it, as a macro whose last form is an atom
  has since the loop arrived. No program in the corpus, the phrasebooks or
  the cartridges met it, and every compiled golden stands as it was.

- **A word told from a list.** `(list? x)` is `true` when `x` is a list,
  the empty one among them, and `false` for a word or a text, so a macro can
  take entries of two kinds and tell them apart: `(quote-if (list? entry)
  (car entry) (&expand entry))` gives a pair's label or a word's own. Where
  `null?` answers `false` for a word and for a list with items alike, `car`
  refuses a word and `eq?` refuses a list, `list?` refuses neither.

- **A reference's marks in the formula syntax.** `(absolute State!B12)`
  writes `State!$B$12`, `(absolute-row Gate!A4)` writes `Gate!A$4` and
  `(absolute-column Gate!D1)` writes `Gate!$D1`, Excel's absolute reference
  and its two mixed ones; a range takes the marks on both its corners, and a
  whole column or row the marks it has. A mark is added and never taken
  away, so the three and `last` stand in either order: after `(define stop
  State!B12)`, `(last (absolute stop))` and `(absolute (last stop))` both
  write `State.last!$B$12`, and a formula filled across a range can cite a
  defined word anchored. A mark needs no sheet: `(absolute B6)` writes
  `$B$6`. A name, a span of sheets, a text, and a row's mark on a whole
  column or a column's on a whole row are refused by name, and the formula
  reader now refuses a call named `ABSOLUTE`, as it refuses `LAST`.

- **A reference's first cell.** `(first-cell-expand reference)` gives the
  first cell of one reference on a sheet as the text `ref` takes: `"B1"` for
  `Tally!B1:E10`, a cell's own address for a cell, its marks as written, and
  a range written backwards its top-left. A whole column or row is refused,
  since a fill's range is never one. So a verb that reads its own last value
  twins the cell its fill is written for, at a word as at an address:
  `(last (ref sheet (first-cell-expand (ref sheet range))))`.
  `sheet-expand`, `range-expand` and `first-cell-expand` read what `last` and
  the marks write, so `(range-expand (absolute stop))` gives `"$B$12"`.

- **`list?` and `first-cell-expand` are reserved names**, so a macro of
  either name is refused, and a define refuses the words `absolute`,
  `absolute-row` and `absolute-column`, the formula syntax's own. None was
  defined in this repository's sources, the phrasebooks, Alonzo's cartridges
  or Buffet.

## 0.11.0

### What changed

- **Lookups compute.** `INDEX`, `MATCH`, `XMATCH`, `VLOOKUP`, `HLOOKUP`,
  `LOOKUP` and `XLOOKUP` now compute wherever a formula does, in
  `frazaro calc`, the page, a build's values and an engine's grid, with the
  four tests a lookup's miss is read by, `IFERROR`, `IFNA`, `ISERROR` and
  `ISNA`. Each answers as Excel documents it: an exact match by value and
  without case, `*`, `?` and `~` as wildcards where Excel takes them, every
  mode and search of `XMATCH` and `XLOOKUP`, `INDEX`'s row and column of 0,
  and each error each function answers. A lookup asked of one range again
  and again, as twenty thousand rows of `VLOOKUP` into one table are,
  searches an index of the range, built once and kept until a cell of the
  range changes, a probe where a walk of the range would be; the answers
  are the ones a walk cell by cell gives. `COUNTIF` and `SUMIF` of a value
  search the same index: a `COUNTIF` from each of 8,000 rows over the 8,000
  took `frazaro calc` 13 seconds and takes 0.09. A sheet of twenty thousand
  rows, each looked up four ways in a table of twenty thousand, computes
  whole in 9.8 ms, where Excel 365 on the same machine takes 83 ms with its
  twenty threads and 757 ms with one.

- **Comparisons answer as Excel's own save does.** Every rule above was held
  to Excel 365's save of a fixture of 165 formulas, and seven were corrected
  to it, so that every cell computed agrees. Two numbers equal to fifteen
  significant digits are equal to `=`, `<>`, `<`, `>` and to `COUNTIF` and
  `SUMIF`: `=0.1+0.2=0.3` is TRUE, as in Excel, where it was FALSE; a lookup
  still matches a number exactly, as Excel's lookups do. Two texts are equal
  without case beyond A to Z too, `="É"="é"` TRUE, an accent still counting.
  In `COUNTIF` and `SUMIF`, an empty cell given as the criterion counts the
  zeros, not the blanks; `"<>20"` counts a text `"20"`, which `"20"` counts
  too; and an error in `SUMIF`'s sum range answers only at a row the
  criterion counts. `MATCH` with -1 walks from the first cell, as Excel's
  does, and match mode 3 of `XMATCH` and `XLOOKUP`, Excel's new regular
  expressions, says not computed where it said `#VALUE!`. A game or a model
  that compared two numbers differing past their fifteenth digit now finds
  them equal.

- **A table read by many formulas is planned once.** A workbook whose
  formulas read one range of formulas from many cells, a table of computed
  keys searched by twenty thousand lookups among them, took memory that grew
  with the readers times the range when it was planned, gigabytes for that
  table; the range is planned once now, by `frazaro calc`, a build and an
  engine's machine alike.

- **Two readings are labelled, not guessed.** A `SUMIF` whose sum range is
  smaller than its range, and a `LOOKUP` whose results are shorter than the
  vector it searches, read cells past the ranges they name, which Excel
  reads and no plan orders: each says `not computed` with the range named,
  where a value could have been read from a cell not computed yet. A sum
  range the size of the range, or larger, computes.

- **A range where one value is wanted computes, as Excel's implicit
  intersection.** A legacy formula that reads a range where one value is
  wanted, `=A1:A10*2` in row 3 or `=IF(Prices>100,"high","low")`, reads the
  range's cell in the formula's own row (in its column, for a range one row
  high), `#VALUE!` where the range holds no cell there and `#REF!` for a
  reference spanning sheets, as Excel does; it said not computed before. A
  dynamic-array formula's range stays an array, not computed until arrays
  come: `frazaro calc` now tells the two kinds apart in a file Excel saved,
  and an OpenDocument file's matrix formulas as arrays. `SINGLE`, which is
  how Excel's file spells `@`, computes in a formula of either kind, and a
  built workbook spells it so that Excel reads it. An engine refuses at its
  load a defined name whose text it cannot read, as it refuses the same text
  in a formula, and a range over a `.last` twin now answers a cell not
  computed where the same range over the sheet does, where it passed the
  cell by.

- **The text functions compute.** `CONCATENATE`, `CONCAT`, `TEXTJOIN`,
  `LEFT`, `RIGHT`, `MID`, `LEN`, `FIND`, `SEARCH`, `SUBSTITUTE`, `REPLACE`,
  `UPPER`, `LOWER`, `PROPER`, `TRIM`, `REPT`, `EXACT`, `VALUE`, `T`, `N`,
  `UNICODE`, `UNICHAR`, `CHAR`, `CODE` and `TEXT`, in the language, so that
  `frazaro calc`, the page, a build and an engine compute them alike. A text
  is counted as Excel counts it, an emoji as one character; a text a
  function would make past Excel's limit of 32,767 is `#VALUE!`, and `&` and
  `CONCATENATE` cut theirs to the limit, as Excel does; `CHAR` and `CODE`
  compute over ASCII and say not computed for a code page's other
  characters, which are the computer's and not the workbook's; `VALUE` says
  not computed of a number written a locale's way, `"1,000"`. Every rule was
  held to Excel 365's save of a fixture of 357 formulas, and every cell
  computed agrees: the save corrected five, counting an emoji as one
  character, `LEFT(text,-0.5)` as `#VALUE!`, `LOWER("İ")` as `i`, `&` past
  the limit and the order of texts below. A number format's code may now
  hold a date or a time, `yyyy-mm-dd`, `dddd, mmmm d`, `h:mm AM/PM`,
  `[h]:mm`, drawn as Excel draws them over its 1900 calendar, with English
  names, in `TEXT` and in a view's `text` rows. A formula's empty text,
  which Excel saves as an empty value, is read as the empty text.

- **Texts are ordered as Excel orders them.** `<` and `>`, a sorted lookup
  and a criterion such as `"<b"` order two texts as Excel does, as its save
  ranks 163 of them: punctuation and signs before digits, digits before
  letters, an accented letter after the plain one, case aside, and hyphens
  and apostrophes passed by until last, so that `"~"<"a"` and
  `"coop"<"co-op"` are TRUE, as in Excel, where they were FALSE; `"ß"="ss"`
  is TRUE too. A comparison that a character the save did not rank decides,
  a tab, `ø` or a letter of most other alphabets, says not computed rather
  than guess; whether two texts are equal is always answered.

- **The date functions compute.** `DATE`, `YEAR`, `MONTH`, `DAY`, `WEEKDAY`,
  `EOMONTH`, `EDATE`, `DAYS`, `NETWORKDAYS`, `WORKDAY`, `TIME`, `HOUR`,
  `MINUTE`, `SECOND`, `DATEDIF`, `YEARFRAC` and `WEEKNUM`, in the language,
  so that `frazaro calc`, the page, a build and an engine compute them
  alike, a game's calendar and its holidays among them. A date is a serial
  of Excel's 1900 calendar, its 29 February 1900 included as Excel keeps it,
  and a date before 1900 or after 9999 is `#NUM!`. A number or a date a text
  spells a locale's way, `"1,000"` or `"1/1/2026"`, now says not computed in
  arithmetic, as in `VALUE` and the date functions, where it answered
  `#VALUE!`: a host reads it by its locale, an English Excel `="1,000"+1` as
  1001. `DATEVALUE`, `TIMEVALUE`, `TODAY` and `NOW` stay not computed, a
  locale's and a clock's, and a workbook that counts its dates from 1904, as
  a Mac's may, has its calendar's functions say not computed. Where Excel's
  documentation is silent, each function answers as Excel 365's own saves
  do: a time a second before midnight is the next day's to `DAY`, and
  February 1900 has 28 days to `EOMONTH`. Two edges where two of Excel's
  saves of one formula disagreed say not computed: a year outside 0 to 9999
  that `DATE`'s months carry back, and `WEEKNUM`'s types past 21.

- **The aggregates by criteria compute.** `SUMIFS`, `COUNTIFS`, `AVERAGEIF`,
  `AVERAGEIFS`, `MAXIFS` and `MINIFS`; `SUBTOTAL` by each of its numbers;
  the database functions, `DSUM`, `DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`,
  `DMAX`, `DMIN`, `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DVAR` and `DVARP`; and
  `COUNT`, `COUNTA`, `PRODUCT`, `STDEV`, `STDEVP`, `VAR` and `VARP` with
  their newer names, `STDEV.S`, `STDEV.P`, `VAR.S` and `VAR.P`, in the
  language, so that `frazaro calc`, the page, a build and an engine compute
  them alike, a game's ledger summed by a stock and a month among them;
  `AVERAGE` moved down into the language with them. A criterion reads as
  `COUNTIF`'s does. A database's criteria are rows of tests under its
  columns' names: a record meets the criteria where it meets every test of
  any row, and a text with no operator, `Dav`, meets a text beginning with
  it, as Excel's filters read one. `SUBTOTAL` passes by every cell that is
  itself a `SUBTOTAL`, and its 101 to 111 pass by a hidden row, which
  `frazaro calc` now reads from an xlsx or an OpenDocument file; its 1 to 11
  over a hidden row holding a cell of the range say not computed, since a
  file does not say whether a filter hid the row, which they pass by, or a
  person did, which they count. A database's test under a name no column
  holds says not computed too, a formula there being Excel's computed
  criterion; a criteria range of one row, its names alone, is `#VALUE!`, as
  is `DGET` of an empty cell, and a whole column's records end with its
  sheet's last cell. A criterion's text with no `*` or `?` is now compared
  as written, a `~` in it too, as Excel's own save shows, where its
  documentation reads `~~` as one `~`: `COUNTIF` of `"~~x"` no longer counts
  `~x`, while `MATCH` of `"~~x"` still finds it, a lookup reading every `~`
  as documented. A `SUMIFS` asked of the same ranges with other values, as a
  summary of accounts by months is, groups the ranges' rows once and answers
  each formula from its group, its sum added in the order a walk of the
  range adds it: such a summary, 97 accounts by 12 months over a ledger of
  twenty thousand rows, computes whole in 12.3 ms, where Excel 365 on the
  same machine takes 13.7 ms with its twenty threads and 94.5 ms with one.

- **Arrays compute within a formula.** An array constant, `{1,2;3,4}`, reads
  as its values; an operator and a function of one value given an array
  compute at each of its values, Excel's lift, the answer as many rows and
  columns as the largest array, a row or a column standing at every place,
  `#N/A` where an array falls short (`{1,2,3}+{10,20}` is `{11,22,#N/A}`);
  and `SUM`, the lookups and every function reading a range read an array as
  a range. A dynamic-array formula reads a range where one value is wanted
  whole, as an array, where it said not computed: `=SUM(A1:A3*B1:B3)` saved
  by Excel 365 sums the products. A legacy formula meets such a range at its
  own cell as before, but inside an argument Excel reads as an array,
  `SUMPRODUCT`'s, a lookup's vector, `INDEX`'s, it reads the range whole
  too: `=SUMPRODUCT((A1:A9>2)*B1:B9)` computes in any workbook, as in Excel.
  In a legacy formula `IFERROR` and `IFNA`, and `VLOOKUP` and `HLOOKUP` but
  for their table, take an array's first value, as Excel 365 computes a file
  saved without the dynamic mark (`=SUM(IFERROR({1,#N/A,3},0))` is 1, and
  `=SUM(VLOOKUP({3,4},A1:C6,3,FALSE))` looks up 3 alone), and lift in a
  dynamic one; `IF`, `CHOOSE` and `IFERROR` lifted take at each place the
  value they choose there, a branch not chosen free to fall short. A legacy
  array formula, entered with Ctrl+Shift+Enter, computes as arrays and holds
  its first value, where it said not computed. `SEQUENCE`, `FILTER`, `SORT`,
  `SORTBY`, `UNIQUE`, `TRANSPOSE`, `SUMPRODUCT`, `MMULT`, `ROWS` and
  `COLUMNS` compute, and Excel's shapers `CHOOSECOLS`, `CHOOSEROWS`, `TAKE`,
  `DROP`, `HSTACK`, `VSTACK`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS` and
  `EXPAND`, in the language, so that `frazaro calc`, the page, a build and
  an engine compute them alike; `COUNTA` counts an array's empty value, and
  `CONCAT` and `TEXTJOIN` past the text limit are `#CALC!`, as Excel 365
  computes them, where they said `#VALUE!`. An array with nothing in it,
  `FILTER` keeping no row, is `#CALC!`, Excel's eighth error value: read
  from the rich value Excel 365 saves it as, and never written as a built
  cell's value, which Excel repairs, the cell holding its formula alone. `:`
  between two expressions that answer references,
  `A1:INDEX(A:A,COUNTA(A:A))`, computes the range spanning them, where it
  said not computed. A dynamic formula whose answer is many values still
  says not computed, `a spill`, until spills come; and an array of more than
  1,048,576 values says not computed, the grid's own limit.

- **A change costs what it reaches, wherever the grid's formulas stand.**
  In an engine's machine one formula text is one shape wherever its cells
  stand, and a shape's readers were read over the box of all its cells: a
  text copied to cells far apart, a formula pasted where a model needs it or
  a netlist's gates shuffled, made readers too wide to file by where a
  change stands, each checked against every changed cell of its sheet, so
  that a frame cost its changes times the grid. Such a shape is now cut into
  pieces of 32 rows and columns, each filed where it stands: `CART.9`'s
  adder of 65,536 bits shuffled, one gate in forty sharing a text with
  another far away, steps a frame after every switch is written in 293 ms
  where it took 26.4 s, and the recalc floors' netlist, the same adder at
  4,096 bits, computes an edit of its carry-in in 7.4 ms where it took 70.4.
  A value written no longer walks every cell of its sheet for the sheet's
  extent, nor every cell of its range's rows: into a sheet of 458,753
  cells, 5.8 µs where it took 5.3 ms. And a frame passes
  from one cell it must compute to the next, where it asked every cell
  computed alone and every shape, and its end clears what it set, where it
  cleared everything: a frame that computes nothing, over 391,168 cells
  alone, 1.4 µs where it took 428. Every value is the same to the bit. The
  census's `(readers ...)` row counts a cut shape's moving reference once a
  piece, as a changed cell is checked against it. Each shape keeps its
  stretches of the order, 8 bytes each and 4 a shape, and a frame's lists 4
  bytes a shape and 4 a word of 64 cells: the netlist holds 0.57% more, the
  large board 0.016% (KERNEL.54).

- **A format says how its cell looks.** A format in the record may say its
  text's weight, slant, size and color, where its text sits across its cell
  and down it, and each of the cell's four edges, a line of Excel's fourteen
  and a color:
  `(format 1 "6B4FC8" general nowrap (font bold "FFFFFF") (align center))`,
  white bold text centered on Lovelace Lavender's deep shade. A look draws a
  cell with what its format says and keeps the cell's own for the rest, so
  that a board's box edges, set once a cell, stand under the looks that draw
  its digits by value, bold and twice the size of its marks. A format that
  says none of them reads and prints as before. A `style` row may name a
  range of written cells, and a `style` or `sentence` row naming a cell no
  row before it wrote is refused naming that cell. For an engine: `Style`
  gains `font`, `align` and `border` (`vla_lang::appearance`'s `Font`,
  `Align` and `Border`) and is marked `#[non_exhaustive]`, with `Style::new`
  for a fill, a number format and a wrap and `Style::over` for a look over a
  cell's own; every grid holds 32 bytes more a slot of its style table.
  `frazaro-core`'s writer writes what a format says: each font and border
  once, a font over the workbook's first so that a bold cell keeps its
  family and size, an edge with no color in Excel's automatic, and an
  alignment where it is not Excel's default; a build into a workbook
  (`--into`) adds its own at the ends of that workbook's lists, over its
  first font. A workbook whose formats say none of them is written byte for
  byte as before. Excel's own reading of each property, set through its
  object model and read back from a written workbook, holds the language
  and the writer, and Excel's own save of each holds the writer's styles
  part property by property (KERNEL.50).

- **An engine's grid holds its values by place, and a twin only where a
  formula reads it.** Every value a sheet's cells hold, a value cell's and
  each formula's of the frame, is kept once, by place, nine bytes a cell:
  an array over the sheet's extent where its cells stand close enough
  together, and where they do not, arrays down its dense columns and every
  other cell by place; a formula's reason, and a formula with no value yet,
  is a slot's kind. A sheet's `.last` twin keeps no cell of its own: where a
  formula reads it, its values stand in a store beside its sheet's, copied
  at each frame's end; any other twin is made from its sheet when a view or
  the grid lent reads it. A first frame is two to three times faster, its
  end no longer making every twin's cells, a whole frame up to 39% faster
  (the netlist's) and an edit up to 35% (the column's), the chain's whole
  frame as fast as it was; Alonzo's frames allocate no more, Life's second
  23 times where 80. Every value is the same to the bit. A twin's extent is
  the rectangle of its cells, as before, and a range over a twin is walked
  there. The census names a sheet kept as an array the same in the door and
  in an engine: a cell of it read alone is `slot` where it was `lookup`,
  and its range `array`. For an engine: `Values::computed` answers an owned
  `Computed`, where it lent one; `Values::lags` and `Values::content` are
  gone; `Machine::workbook` lends a copy of the grid, its twins' cells made,
  from `&self`, where it made them in place behind `&mut self` (KERNEL.49).

- **An engine's grid holds a filled formula once.** A formula written over
  a range is held as its rectangle and its text, never as its cells; a
  value or a formula written into part of it cuts it into at most four
  rectangles of the same formula, and one written over its first cell moves
  its text to the first cell left, as before. The rows are read into
  records, a range never made into its cells, and a cell written twice is
  refused at the first such cell, as before. A value cell's error keeps the
  text it was written with: `(error "#n/a")` views as written and reads as
  `#N/A`. With its values by place, above, the large board of 798,731
  formula cells holds 77 MB after two frames where it held 321, 96 bytes
  a formula cell where 401, and 194 MB at its peak where 339; Life at
  sixteen times its window 130 MB where 405, and 239 at its peak where 481.
  The two load in 0.39 and 0.33 s, where each took about 0.6. Every value,
  view and census line is the same. For an engine: `Draft`'s fields are
  methods, a sheet found or made (`find_sheet`, `ensure_sheet`), a cell's
  content and line (`content`, `line`), a sheet's cells walked in order
  (`cells`), every formula's text (`formulas`), a cell put or taken out and
  counted (`put`, `take`, `count`), the formulas' saved values (`values`)
  and the workbook the rows make (`workbook`), and `Draft::of_workbook`
  drafts a workbook's cells; `Env::model` is gone, the evaluator asking a
  grid only what it reads (`find_sheet`, `sheet_name`, `sheets`, `rows`,
  `walk`, `written`), which `Calc` answers from its workbook;
  `Machine::workbook` makes the grid it lends from the machine's own
  (KERNEL.49).

- **An engine plans a filled formula once.** The order a frame computes its
  cells in is found over each fill's rectangles and each formula alone,
  where it was found over every cell, and kept as blocks, a shape's cells on
  a sheet at a level, where it was a list of every cell, and as that list
  too where the order holds at most 262,144 cells, 16 bytes a cell; a cell
  is planned alone only where a fill reads itself, two fills read each
  other's cells, or a formula reads a defined name, a span of sheets or a
  text this version does not read. The large board of 798,731 formula cells
  holds 10.8 MB after two frames, 13.5 bytes a formula cell, where it held
  77 MB, and no more at its peak, where it held 194; Life at sixteen times
  its window 19.0 MB, 18.6 bytes a formula cell, where 130, and no more at
  its peak, where 239. The two load in 13 and 15 ms, where they took 0.39
  and 0.33 s. A grid whose fills read each other's cells, planned cell by
  cell, loads slower than it did: Alonzo's Sand in 0.22 s where 0.08, and
  computes a frame 8% slower. Every value, view and census line is the
  same, and every frame. For an
  engine: `Shapes::order` walks the order, an iterator where it lent a
  slice; `Shapes::plan` and `Shapes::replace` are gone, a machine
  planning its own grid (KERNEL.49).

- **A grid saves as its fills.** `Machine::view` answers a fifth
  projection, `fills`: the record with each fill's formula printed once, a
  `formula` row over each of its rectangles with the text at the
  rectangle's first cell, every other row the grid's. The loader reads it as
  the fills, so that a save of every sheet's fills loads as the grid it came
  from and views as it. The large board's save is 29.7 MB where its grid's
  record is 521, and loads in 1.4 s where 25; Life at sixteen times its
  window 27.8 MB where 562. `view::FillGrid` and `view::view_text_fills`
  print it over a workbook (KERNEL.49).

- **A formula reads another cell's formula.** `ISFORMULA(B5)` is TRUE where
  `B5` holds a formula, and `FORMULATEXT(B5)` its text as Excel's formula
  bar shows it, `#N/A` where it holds none, so that a game can hold a
  person's formula to what a level allows, and
  `=SUMPRODUCT(--ISFORMULA(A1:A9))` counts a range's formulas, as in Excel.
  The text is the one the view
  record prints, a filled cell's its first cell's moved to it, a legacy
  array formula in its braces; where Excel 365 may show the formula with an
  `@` it says not computed, `a formula Excel shows with @`, rather than
  guess where Excel puts it. A formula changes only when a cell is written,
  and the frame after a write that changes one computes every cell, so that
  a formula rewritten to the same value is read anew. A cell reading its own
  formula is a cycle, as a reference to its own cell always is in the
  language (KERNEL.53).

- **A workbook read with its looks.** `frazaro reflect book.xlsx --looks`
  prints the workbook as the view record prints each of its sheets whole:
  its gridlines, its columns' widths, hidden and formats, the heights a
  person set and the hidden of its rows, and each cell's format, its fill,
  its number format, its wrap, its text's weight, slant, size and color,
  its alignment and its borders, every color read through the workbook's
  theme, tints and palette to six hex digits as Excel draws it, and every
  built-in number format as Excel reads it, held to Excel's own reading
  of two workbooks of a case a row, so that a reflected workbook keeps its
  looks. Its rows load as an engine's: a formula's saved value is
  a `value` row after the formula and a date its serial number, where the
  relations' rows, unchanged without the flag, are refused at the first
  formula as a cell written twice. What the record cannot hold, a cell with
  a format and no value, a merged range, a conditional format, a font's
  family, a pattern, is left out and said on stderr, and
  `--looks --counts` counts it; a number format the language does not draw
  is printed as the file holds it, and a load refuses it by name. A
  workbook the core writes now keeps a row's height and its hidden and a
  sheet's hidden, which it dropped. An OpenDocument file's looks read the
  same: `frazaro reflect book.ods --looks` resolves each cell's style up its
  chain, spells its data style as Excel's number format code, and reads
  each sheet's gridlines from its settings. Excel's own `.ods` save is read
  case by case as Excel reads the workbook it saved, but where Excel's
  writer leaves a look out or writes it otherwise, and a column's width
  there is the length Excel wrote at the saving screen's own scale.
  LibreOffice's own save reads the same way: its paddings and the digits
  that show a space are kept, its currency symbols are the locale's, and
  its tints and widths are LibreOffice's own, a few units and a few
  percent from Excel's. The page's Reflect pane prints a workbook with its
  looks too, the fourth choice of its Show list, its status line saying what
  the record could not hold, and the C linkage gains
  `frazaro_reflect_looks`. For a
  reader of the
  language: `rows::Record`, `rows::record_line` and `Sink::record` spell
  and carry the record's own rows, and `calc::dates::serial_of` is public
  (KERNEL.57).

- **A value typed into an empty cell costs the formulas that read it.** In
  an engine's machine, a value written into a cell the grid did not hold made
  the next two frames compute every formula. An added value cell is now
  followed as a changed one is, the next frame computing the formulas that
  read it by its place, and the frame after the formulas that read its twin.
  One value typed into an empty cell of the large board costs its next two
  frames 0.7 and 0.6 µs where they took 30.3 ms each, Life at sixteen times
  its window 0.8 and 0.6 µs where 33.8, and `CART.9`'s adder of 65,536 bits
  shuffled 2.0 and 0.3 µs where 107 and 100 ms; on the recalc floors'
  netlist, a value typed into a fresh cell and the frames until the grid is
  still take 3.5 µs where they took 6.9 ms. A sheet a write grows below
  takes its new rows where it stands, a row typed below the adder's 458,753
  cells 6.0 µs where it took 16.5 ms; one grown to the right moves its
  values row by row, 1.8 ms where 18.0; a twin's store follows its sheet's
  at the frame's end the same way; and a plane an engine views is kept
  through every write, each cell written given its byte, where every write
  dropped it until the frame's end drew it again from every cell of its
  sheet. A twin cell a formula's first value gains no longer makes the next
  frame compute every cell either, and the first frame after a load no longer
  walks each sheet for its twin's extent: the large board's 88 ms where 104,
  Life x16's 55 where 74. Two kinds of function read a sheet's extent itself
  beside the cells they read: an approximate match, which bisects its vector
  between the extent's first and last places along it, and a database
  function, whose records end at its sheet's last row. A value written beyond
  the extent moves their answers though no cell they read changed
  (`=MATCH(4,A:A,1)` over a column of 1, 5, 2 and 3 answers 1, and 4 once a
  value is written into `C8`), so a sheet whose extent moved has every formula
  calling one computed at the next frame, and a twin's at the frame after.
  Every value is the same to the bit. For an engine:
  `Library::declare_reads_extent` declares a function that reads `Env::extent`
  itself, and `Library::reads_extent` asks whether one is; the language
  declares `MATCH`, `XMATCH`, `VLOOKUP`, `HLOOKUP`, `LOOKUP`, `XLOOKUP` and its
  twelve database functions, a registration takes a name's declaration away,
  and a function of one's own that reads the extent and is not declared keeps
  its answer until a cell it reads changes. A window's changes after a write
  that added a cell name the cells they changed, where they answered whole,
  and answer whole where a sheet's extent moved, which the record names in its
  head. Each grid holds 20 bytes more a sheet, and its library 1,065, the
  eighteen names declared (KERNEL.56).

- **For engines: what the lookups, texts, dates and criteria add.**
  `vla_lang::calc::Indexes` holds a grid's indexes, and
  `Env::indexes`, a provided method answering `None`, is where an
  environment of one's own may keep them; `calc::criteria` and `calc::index`
  are public. The census names a vector a run's cells search alike by a read
  of its own, `keyed`. `Env::dynamic`, a provided method answering `false`,
  is how an environment of one's own says that a cell holds a dynamic-array
  formula; `rows::Sink::array`, a provided method, and `rows::ArrayKind`
  carry an array formula's kind from the reader. `calc::texts` is public:
  `length`, a text's length as Excel counts it, `units`, its size as Excel's
  limit measures it, and `MOST`, that limit. `eval::compare` and
  `eval::binary` order two texts as Excel does, a character Excel's save did
  not rank weighed after the ones it did, by its code point, where a
  formula's cell says not computed. `calc::dates` is public, `label_1904`
  the library a door gives a workbook of 1904 and `CALENDAR` the functions
  it labels; `calc::Library` is `Clone`. In frazaro-core,
  `reflect::calc::collect_dated` reads a workbook with its date system,
  `reflect::calc::dated` makes its library, and `reflect::Source::date1904`
  is a provided method. `rows::Sink::hidden_row`, a provided method, carries
  a hidden row from a reader, which a door's model holds in `Sheet::rows` as
  an engine's `row` rows do. `calc::agrees` holds two numbers agreeing when
  their fifteen significant digits, as each spells them, are at most one
  unit of the last apart, where they had to round to the same fifteen, so
  that a computation a few units in the last place from a host's no longer
  differs across a rounding boundary. Alonzo's cartridges and Buffet's
  compute every frame as they did (KERNEL.8).

- **For engines: what the arrays change.**
  This release changes the public surface of
  `vla_lang::calc`, so its version is 0.11.0. `Arg::Array`, an operand that
  is an array (`calc::Array`, its values shared by a count); `Expr::Array`,
  an array constant, and `Expr::Range`, `:` between expressions with its
  `RangeExpr::reach`, the plan's edges for it; `Content::ArrayFormula`, a
  legacy array formula; and `ErrorKind::Calc`, `#CALC!`. `ErrorKind`, `Arg`,
  `Expr`, `Reason` and `Content` are marked `#[non_exhaustive]`, and the
  new `Param` with them, so that a kind added after this breaks no match
  outside the language: a match of one's own gains a wildcard arm once. A
  function's parameters have classes (`calc::Param`: a value, lifted over
  an array given; a value forced, one value in a legacy formula; a
  reference or an array, handed whole; an array, its expression read as
  arrays), given at `Library::register_classed`; `Library::register` gives
  every parameter the value's, so that a function registered there is
  lifted over an array and never sees one; `Library::register_arrayed`
  registers a function answering an operand (`eval::Arrayed`).
  `Env::array_formula`, a provided method answering `false`, is how an
  environment of one's own says a cell holds a legacy array formula;
  `Ctx::result` is a formula's answer as its cell holds it, `Ctx::arrays`
  whether the expression being evaluated reads a range whole,
  `Ctx::reads_arrays_by_kind` whether the formula does by its kind, and
  `Ctx::as_values` and `Ctx::forced` the reading of a value forced. A run of
  an engine's machine computes a shape whose formula holds an array, and
  every shape of dynamic formulas or legacy array formulas, at each of its
  cells by `Ctx`, and its program is not lowered (`(unlowered array)` in
  the census). The formula syntax writes and reads `(quote ((1 2) (3 4)))`
  as `{1,2;3,4}` and `(: a b)` as `a:b`. Alonzo's cartridges and Buffet's
  compute every frame as they did (KERNEL.8), each grid 2,745 bytes larger,
  1,601 of them the twenty-one names.

## 0.10.1

### What changed

- **For engines: a frame says how much it changed.** After a frame
  completes, `Machine::changed` answers how many formula cells it changed
  the value of, to the bit, and `Machine::changed_on` how many of them
  stand on a sheet, so that a host stepping a grid until a cascade
  settles, as a game at rate zero does after a click, steps again while
  something still moves and stops when nothing does: a frame that changed
  nothing, with no write before it, is followed by frames that change
  nothing. The frame right after a write is never that proof, since a
  formula reading a written cell's previous frame sees the write a frame
  later. `Machine::reached` answers how many formula cells the frame
  computed, every one at a frame that computes them all and otherwise those
  its changes reached, so that a host can see what an edit cost. Each is
  read in constant time and kept until the next frame ends, so a step that
  yields answers for the last complete frame. A frame costs what it cost,
  natively and in the browser, on Alonzo's boards up to 1280 by 800. No
  call, record or export changed (KERNEL.48).

## 0.10.0

### What changed

- **For engines: a fill's cells read and folded as slices of numbers.** A
  run of a fill's cells side by side in a row now reads a reference into
  the previous frame's sheet as one slice of that sheet's numbers, folds
  `SUM`, `MIN`, `MAX`, `AND` and `OR` over a range that moves with the cell
  slice by slice, turns `NOT` over a lane in place, and answers an `IF`
  between two literals by its condition at each cell, where each did the
  same work one cell at a time. Every answer is the one a cell computed
  alone gives, to the bit: the same additions in the same order, and a
  cell whose reference leaves the array, or meets a value that is not a
  number, computed as before. Alonzo's Life steps 33% faster natively and
  34% in the browser, its glider gun 26% and 25%, Sand 8% and 6%; a
  sheet's cells read in the frame being computed, Sand's own sheets and a
  spreadsheet's, are read as before. A previous frame's sheet that a
  formula reads, kept as an array, holds nine bytes more a cell; a
  spreadsheet's, which no formula reads, holds nothing more, and its
  recalculation is as fast as before or faster. The census names the new
  path `stride`. No call of the crate changed (KERNEL.43).
- **For engines: a formula cell computed on its own runs its formula
  compiled once.** A cell no run holds, a game's state cells or a
  spreadsheet's cells that read one another, was computed by walking its
  formula's parse, about 250 ns a cell on Alonzo's Kairos and 83 a balance
  on the recalculation floors' `chain`. Each formula is now compiled once,
  when the grid is loaded or a write makes it, into a short program over
  registers of numbers, and a cell computed alone runs it, in about 40 ns
  and 18. A value the program does not hold, a text, an error or a cell
  not computed, hands the cell back to the walk, so that every answer is
  the walk's, to the bit; and a run of fewer than sixteen cells runs its
  cells' programs too, cheaper than its own start. Alonzo's Kairos steps
  45% faster natively and 47% in the browser, Buffet 30% and 25%,
  `chain`'s whole frame 74% faster and its edit 55%; Life, the gun and
  Sand step as before, within 1%. A load is up to 5% slower and holds half
  a kilobyte to two more a formula shape. The census marks a shape whose
  cells computed alone keep the walk, and why: `(unlowered text)`. No call
  of the crate changed (KERNEL.44).
- **For engines and spreadsheets: a sheet read in the frame being computed
  is read as an array.** A sheet whose formulas read a range of it, or whose
  fill's cells read a cell of it that moves with them, now keeps the frame's
  values in an array beside its cells, each formula's value written as the
  cell is computed and each value cell's as it is written, so that
  `SUM(B2:M2)` over its own sheet folds over the array where it searched the
  sheet's cells row by row, and the slices and folds above read the frame
  being computed as they read a previous frame's sheet. A fill's cells one
  below the other, `=A1*2` down a column, now read the column beside them as
  one column of the array's numbers. Every answer is the one the cells give
  read one by one, to the bit: a range holding a cell not computed answers
  its reason as before, its sheet read through its cells until no reason
  stands. The recalculation floors' `sums` computes its whole frame 3.6
  times faster and its edit 2.3 times, now 2.5 times faster than Excel on
  twenty threads, and `column`'s whole frame 37% faster; Alonzo's Sand steps
  18% faster natively and 17% in the browser, and a grid that scores 20,000
  candidates every frame, a game's mind, takes less than half the time
  natively and 45% less in the browser; Life, the gun, Kairos and Buffet
  step as before, and `chain`, which keeps no array, as before to 5% slower.
  A sheet that keeps an array holds 33 bytes more a cell of its extent, and
  a load that makes one is up to 9% slower; a sheet whose cells only cells
  computed alone read, or only references every `$` holds, keeps none. The
  census names these reads `stride`, `slot` and `array`, as it names a
  previous frame's, and a door's census names the arrays its machine would
  keep. No call of the crate changed (KERNEL.31).
- **For engines and every door that views a grid: a number format may be a
  code of Excel's.** A format row's number format, `general` or `text`
  until now, may be a code in quotes, `(format 2 none "0.00" nowrap)`, so
  that a cell holding 1 under it draws `1.00`, right-aligned as a number.
  This version draws one to four sections (a positive number's, a
  negative's, zero's and a text's), the digit placeholders `0` and `#`,
  the point, the thousands, thousandths and percents, quoted and escaped
  literals, the characters Excel draws unquoted and any character outside
  ASCII, so that `▲0.00;▼0.00;=0.00` draws a glyph beside its number. A
  code holding anything else, a color, a condition, a date, an exponent, a
  fraction, a width or a fill, is refused by name with what draws instead
  (`grid-format-code`). A number becomes its text as Excel draws it: its
  fifteen significant digits, rounded half away from zero to the code's
  decimals, so 2.675 under `0.00` is `2.68`; and a negative that draws as
  zero under one section draws without its minus, so -0.4 under `0` is `0`,
  as Excel's own run of every case confirmed. The view record prints the
  text in a `text` row after the cell's value,
  `(text "Portfolio" "B5" "1.00")`, so that a viewport draws it and never
  respells a value; a load skips the row, so a save loads as before; and a
  record whose formats hold no code prints none, byte for byte as before.
  The workbook writer defines each code in the styles part, a built-in
  Excel draws alike in every locale by its id and any other from 164, into
  a workbook of one's own as well (KERNEL.47).
- **For cartridge authors: a formula written as an expression.**
  `(formula-expand (if (> Input!B5 0) (+ A1 1) 0))` expands to the text
  `"=IF(Input!B5>0,A1+1,0)"`, so a formula row can be composed from
  expressions and your own macros, a macro called inside the expression
  expanding before the formula is written, where `&expand` could only join
  pieces of text. The formula is written in the spelling Excel's files
  hold: no spaces, the fewest parentheses Excel's precedence allows,
  upper-case function names, a sheet quoted only where it must be, a
  number and a text as you wrote them. A reference is a symbol (`A1`,
  `Input!$B$5`, `Tally.last!B16`) or, for a sheet name with a space or an
  address a macro computes, `(ref "Q1 Data" "A1")`; an error is
  `(error "#N/A")`; a text in quotes is always a text. What a formula
  cannot spell is refused by name rather than renamed: `tax-rate` (which
  a formula would read as `tax` minus `rate`), `&HFF`, a statement, an
  array constant. A formula string in a row is untouched, and writing one
  you already have as an expression gives the same bytes. For tools,
  `vla_lang::formula_syntax` writes an expression and reads a formula's
  text back into one. In the add-in, a `deflambda` body now refuses a
  program's form by name, where it wrote `(new x)` as `new(x)` (VLA.4).
- **For embeddings: `NumFmt` holds a code, and loses `Copy`.**
  `NumFmt::Code` holds a `vla_lang::numfmt::Code`, a code this version
  draws, parsed once; `NumFmt::id` is `NumFmt::builtin`, Excel's id where
  it has one; and the core's `ooxml::cellxfs_fragment` takes the codes'
  ids in the workbook it appends to. The public surface changed, so this
  release is 0.10.0 (KERNEL.47).

## 0.9.4

### What changed

- **For engines: a window's changes, so that a host repaints only the
  cells that changed.** A host that draws a grid from a machine's values
  viewed its whole window at every frame to learn whether anything in it
  had changed: Alonzo's still card, an 80 by 50 window of 401 formulas
  that change once in 30 frames, cost 0.17 ms natively at every frame, and
  Buffet's market sheet 0.05. `Machine::view` now answers a fourth
  projection, `changes`: a row naming the sheet, the window, the frame
  before the last complete one and that frame, and how many cells changed,
  then each changed cell's rows as the values print them, so that a host
  holding the window's values at the frame before, and replacing those
  cells' rows with these, holds its values now, byte for byte. A still
  window answers its first row alone, in under a microsecond natively, and
  a changing one about half a microsecond a changed cell: Life's window 0.3
  ms where its values take 1.5. Where the machine cannot say which cells
  changed, before the first frame, at a frame that changed more cells than
  it keeps room for, after a write that changed a formula or added a cell,
  or while a value written since lies in the window, the row ends `whole`
  and the host views the window as before. A value the values spell as
  they did, a formula's 0 turned to -0, both spelled 0, is no change. The
  refusal of a projection the grid does not have names the fourth. No call
  of the crate changed (KERNEL.42).

### Known open security items

**Closed this release:** none yet. Standing advice unchanged. The full list
of open items is in `docs/BETA_REARVIEW.md`, in plain words in `README.md`.

## 0.9.3

### What changed

- **For engines: a formula written into a running grid, in the time its
  cells take.** Writing a formula over a range of a running machine took
  time that grew with the square of the range. Alonzo's Life rule rewritten
  whole, 62,964 cells, took 15.4 s where the cartridge loads in 40 ms;
  Sand's largest fill took 16.4 s; one cell written over the first cell of
  a fill took 0.82 s; and a fill's own text written again took 1.8 s to
  change nothing. They now take about 40 ms, 120 ms, 15 ms and 4 ms
  natively, most of Sand's being its plan read again, as a load reads it,
  and a write of a few cells into a large grid costs what it did within a
  few milliseconds.
  A cell written over a fill's first cell now leaves the rest of the fill
  one shared formula, its first cell left holding the text, where each of
  its cells was given its own copy. And the plan a write leaves is the plan
  a load of the same grid makes: `Machine::census` after a write prints
  what a load of the grid prints, its shapes numbered from the grid's first
  cell, and `Machine::formulas` counts the shapes a cell holds, where a
  write kept the shape of a fill it replaced. Every value, every record and
  every count a write answers are what they were, and no call of the crate
  changed (KERNEL.34).
- **For engines: a frame's start in time with the cells a change can
  reach.** A machine followed each changed cell to the cells that read it
  by checking every reader of the cell's sheet, every formula shape's
  reference to it, so a grid written one fill a row or a column, or a
  formula a cell, paid a check for each of its shapes at every change.
  Alonzo's Life written one fill a row took 16.8 ms a frame against one
  fill's 2.7, written one fill a column 25.9, and Sand written by rows 43.7
  against 3.7. A sheet with 16 readers or more now keeps them by the rows
  or by the columns a changed cell must stand on to reach them, a band of
  them still long kept again by the other, so that a changed cell is
  checked against the few around it: those frames now take about 3.0, 3.6
  and 4.1 ms natively, and Life's first 20 rows written a formula a cell
  440 ms to about 14. The census prints the most readers one changed cell
  of such a sheet meets, `(readers "<sheet>" n (most k))`; a sheet of fewer
  readers is checked as before, and its row is as it was. Every value is
  what it was, and no call of the crate changed (KERNEL.35).
- **For engines: a window's values, what a host draws, without its
  formulas' texts.** A machine viewed a window as its record, every
  formula's text in it at every view, each cell of a filled formula given
  its first cell's text moved to it, or as a plane, a byte a cell. A host
  that draws a grid from the record every frame paid for every text: an 80
  by 50 window of one short formula took 10.3 ms natively where the frame
  computing it took 0.2, and the same window of Alonzo's Life 63 ms.
  `Machine::view` now answers a third projection, `values`, the record less
  its `formula` rows, every other row as the record prints it: those
  windows in about 1.7 to 1.9 ms natively, and 1.3 to 1.4 in the browser.
  `view::ValueGrid` is the projection and `view::view_text_values` its
  text, beside `view::Grid` and `view::view_text_valued`. A view also reads
  a sheet's extent from what a machine or a recalculation keeps, where it
  walked every cell of the sheet for it, so a window of a sheet of 64,000
  cells is 0.3 to 0.75 ms faster, its record as it was
  (`calc::Values::kept_extent`, provided, so that no implementation outside
  the crate changes). The refusal of a projection the grid does not have
  names the third. No call of the crate changed (KERNEL.37).
- **For engines: a frame's end copies what changed, however much changed.**
  When a frame of a running machine finished, the cells it changed were
  copied into the twins, the sheets that hold the last frame, only while
  they were no more than half the cells; past half, the machine walked
  every cell of every sheet instead, so a frame that changed most of its
  grid paid for all of it again at its end, and one cell more than half
  made the end five or six times dearer. A synthetic board game's opponent
  of 20,000 candidate rows, 240,002 formulas of which 220,413 change every
  frame, spent 7 to 9 ms of a 13 to 16 ms frame there. A frame's end now
  copies the changed cells at every share into every twin kept as an array,
  as every twin of Alonzo's cartridges is: natively, that frame takes about
  8.9 ms, a Screen of 320 by 200 changing every cell 1.7 ms where it took
  2.4, one of a million cells 28 where it took 55, a grid of 40,000
  formulas beside 200,000 values 2.3 where it took 7.9, and the recalc
  bench's `column` edit 1.5 where it took 2.4 to 3.3. A sheet too sparse
  for an array keeps the old rule, which stands where its two ways cost the
  same, and its frames cost what they did. A frame's end that walks, after
  a write into a sheet viewed as a plane, now makes a twin cell left behind
  its array where it passes it, rather than each such cell first. The
  machine keeps room for every formula's change, four bytes a formula, made
  with its plan. Every value is what it was, Alonzo's cartridges' frames
  are unmoved, and no call of the crate changed (KERNEL.36).
- **For packagers: each crate carries its licence and the NOTICE.** A
  crate's package is its own folder and nothing beside it, so the Apache
  License's text and the `NOTICE`, kept at the repository's root, never
  reached crates.io: no package of `vla-lang`, `frazaro-core` or `frazaro`
  before this release held either. Whoever passes a crate on, vendored,
  packaged for a distribution or built into a program of their own, owes
  the next recipient both under the Apache License, and had to fetch them
  from the repository. Each package now holds them as `LICENSE` and
  `NOTICE`, and the door's also the Mozilla Public License's text as
  `LICENSE-MPL`, for the English phrasebook it carries. No code changed.

### Known open security items

**Closed this release:** none yet. Standing advice unchanged. The full list
of open items is in `docs/BETA_REARVIEW.md`, in plain words in `README.md`.

## 0.9.2

### What changed

- **A grid's plan, printed before anything computes it.** `frazaro calc
  <file> --shapes` computes nothing and prints how an engine's machine
  plans the workbook: a row of totals; a row for each sheet saying how many
  readers a changed cell of it is checked against; and a row for each
  formula shape, a formula filled or repeated over many cells, with its
  cells, the levels of the dependency order it spans, the cells of a level
  computed together and those computed one at a time, and the path each of
  its reads takes, an index into an array, a lookup, a range walked through
  its cells at each cell, a part computed once. What a model or a game
  costs is read before a frame runs: a rule written one fill a row instead
  of one fill a formula shows its formulas as hundreds of shapes of a few
  texts, and a sum over a range of its own sheet shows the range walked at
  each cell. For engines, `Machine::census` prints a machine's own plan,
  its twins read as it keeps them, and `Shapes::census` a plan a door made
  of a workbook. Nothing computes differently, and a plan keeps for this
  only where each level of its order ends, four bytes a level (KERNEL.30).
- **A macro that walks a long list, in time with its length.** A macro
  that loops over a list by `cdr`, as a phrasebook's `tablespec` walks a
  table of rows or a cartridge's source walks its notes, took time that
  grew with the square of the list wherever the language expands it: the
  command line, the page and an engine's pass. A table of 2,000 rows took
  10.6 s to expand; it now takes 28 ms, and an ordinary program expands in
  about a quarter less time. Every expansion is the text it was, the
  reference in Excel already worked this way, and nothing in the crate's
  interface changed for an engine (VLA.2).
- **For engines: a grid loads in a third of the time, and three kinds of
  frame are quicker.** A machine planned its grid by walking every formula
  cell's references one cell at a time; it now reads each formula shape's
  references once. Alonzo's Sand, 189,000 formulas, loads in 160 ms where it
  took 507, natively and in Chrome alike, where the page froze for 600 ms;
  Life and the gun load in about half the time. In a frame, a reference that
  holds its column, read across one row, is read once rather than at every
  cell, and a row of neighbouring cells a formula reads is checked as one
  range when a cell changes: Sand's steady frame went from 15.6 to 10.5 ms,
  and a person's session of 1,100 frames from 1.86 s of stepping to 1.26.
  Every value is the one it was, and no call of the crate changed
  (KERNEL.33).

### Known open security items

**Closed this release:** none yet. Standing advice unchanged. The full list
of open items is in `docs/BETA_REARVIEW.md`, in plain words in `README.md`.

## 0.9.1

### What changed

- **For engines: the language's other functions computed across a filled
  formula's cells at once.** `ROW`, `COLUMN`, `MOD`, `INT`, `ABS` and `SIN`
  are now computed for all of a filled formula's cells together wherever
  every value they are given is a number, and `ROW()` and `COLUMN()` from
  the cells themselves; `CHOOSE` computes each of its values only at the
  cells that choose it, as `IF` computes each branch only at the cells that
  take it. Any other cell, where a value given is a text, a truth value, an
  empty cell, an error or a range, is computed exactly as before. A grid
  that calls them in every cell steps faster: a running balance whose
  entries are `=MOD(ROW()*7,13)` about a quarter faster to compute whole,
  twelve months of `=MOD(ROW()*31+COLUMN()*17,97)+$P$1` about a quarter
  faster whole and after an edit, and Life's first frame, a soup computed
  from `ROW()` and `COLUMN()`, twice as fast. A rule may compute its cell's
  place, `MOD(ROW(),2)`, or choose a value with `CHOOSE`, at no cost beyond
  a column computed once and read through its twin. Every value is computed
  exactly as before (KERNEL.28).

### Known open security items

**Closed this release:** none yet. Standing advice unchanged. The full list
of open items is in `docs/BETA_REARVIEW.md`, in plain words in `README.md`.

## 0.9.0

### What changed

- **For engines: a frame of a grid steps about thirty times as fast, and a
  frame where little changes costs little.** A frame now computes
  only the cells whose reads changed: a change is followed from the cell
  that changed to the cells that read it, and a cell computed to the value
  it held changes nothing further, so a frame in which a glider crosses an
  empty board computes the few hundred cells around it. A formula filled
  over many cells is computed at all of them at once,
  one step of the formula at a time, where each cell used to walk the whole
  formula alone; a constant, and a reference every `$` holds, is read once
  for all of them; the language's `SUM`, `MIN`, `MAX`, `AND`, `OR` and
  `NOT` are computed there by the library's own rules, a range of the
  previous frame walked where it stands; and numbers and truth values pass
  from one step of a formula to the next as numbers and truth values, with
  no kind to check. The previous frame's values, which a rule reads through
  each sheet's hidden twin (`Screen.last`), are kept as an array, the
  twin's cells made from it only when something reads the twin as a sheet,
  so that reading one is an index and a range of them a walk of the array, and this frame's are kept at each formula's place in the
  order of evaluation, where a map held them; a reference finds the sheet
  it names once, when its formula is placed; a function's arguments no
  longer cost an allocation; and a part a formula writes more than once, as
  Life's rule writes `SUM(Screen.last!A1:C3)-Screen.last!B2` twice, is
  computed once for all of its cells. A frame of Life on a 320 by 200
  Screen, 62,964 formulas, steps in about 3 ms natively and 4.3 ms in
  WebAssembly in the browser, over 230 frames a second, where 0.8.1 took
  about 100 and 138; Gosper's glider gun steps in about 0.015 ms. A frame
  makes about eighty allocations where it made a quarter of a million.
  Every value is computed exactly as before (KERNEL.20, its first four
  slices, KERNEL.26 and KERNEL.27).
- **For embeddings: `Machine::workbook` borrows the machine mutably.** The
  grid it lends holds each sheet's hidden twin (`Screen.last`), whose cells
  an engine's frame now makes from the previous frame's array only when
  something reads them, so `workbook` makes them first and takes
  `&mut self`. A caller that asks it for a sheet's place or name asks the
  machine instead, `Machine::find_sheet` and `Machine::sheet_name`, which
  take `&self`. `Machine::view` is unchanged, a view of a twin reading its
  cells through the machine, and the `Values` trait gains two methods with
  defaults, which an implementation keeps without a change (KERNEL.27).
- **For everyone who builds a workbook: it arrives with its values.** A
  workbook `frazaro build` writes, and the web page's *Download as .xlsx*,
  now holds in each formula's cell the value the formula computes, as a
  file Excel saved holds the values Excel computed, so that a viewer or a
  script that calculates nothing shows `15` where it showed an empty cell.
  The values are the declared subset's, the ones `frazaro view` prints; a
  formula outside the subset holds none. Excel and every other host still
  compute every formula when they open the file. Built again from the
  subset's fixture, every value the file holds is the one Excel 365 saved
  for the same formula, spelled as Excel spells it. A build into a workbook
  of your own (`--into`) holds none, since its formulas read your
  workbook's cells, which the build does not read. A build takes about 3
  to 5% longer and its file is about 2% larger (KERNEL.20, its fifth
  slice).
- **For everyone whose program fills a range with a formula that reads
  another sheet: the workbook opens in Excel.** `Put formula "=Data!A1*2"
  into range B1:B10.` built a file Excel refused to open, since the file
  held the filled formula as one shared formula, which Excel never does for
  a formula that reads another sheet. Such a fill is now written as Excel
  writes it, each cell with its own formula; one that reads only its own
  sheet is still held as one shared formula (PORT.13).
- **For everyone: text a stranger wrote is refused by name, never a crash.**
  A program, a phrasebook or a cartridge holding lists nested more than 64
  deep is refused by name (`vla-form-too-deep`). Before, the reader
  recursed until the stack gave out, and a few kilobytes of nesting crashed
  the command line, the web page or an engine; the add-in's reader recursed
  the same way. Three more limits refuse by name what used to crash or
  hang:
  - a formula past Excel's own limits of 64 levels or 8,192 characters
    (`calc-formula-too-deep`, `calc-formula-too-long`), which an engine's
    load refuses and `frazaro calc` labels in the cell;
  - in the command line, the web page and an engine, which copy a macro's
    arguments, a macro that deepens its argument at every application
    (`vla-form-too-deep`) or doubles it (`vla-macro-expansion-too-large`,
    past a million forms in one application). The add-in shares a macro's
    arguments, so such a macro meets its 5,000-application limit there, as
    before.

  A chain of operators as long as Excel holds, `=1+1+...` to 8,192
  characters, now computes where it crashed an engine. Real programs nest
  at most 10 deep and real formulas 6, so nothing within the limits changes
  meaning. The `vla-lang` crate's published package now runs its own tests:
  six laws over generated programs, the limits held on a small stack, and a
  harness that knocks at every door with mutated text (VLA.1).
- **For macro authors: a macro reaches a column, an address and a text's
  characters as it reaches a row.** Ten primitives join the seventeen that
  compute while a macro expands. `-expand` and `*expand` subtract and
  multiply. `quotient-expand` and `mod-expand` divide whole numbers as
  Excel's `QUOTIENT` and `MOD` do. `&expand` joins pieces into one text,
  so that writing an address or a formula's text no longer needs the
  leading-quote trick of `symbol`. `characters-expand` splits a text into
  its characters, so a picture written as a string can become cells.
  `address-expand` writes `"B3"` for row 3, column 2, and `row-expand`,
  `column-expand` and `column-letters-expand` read an address or a column
  back. Each refuses by name what it cannot compute: a fraction to divide,
  a zero divisor, a row or a column past Excel's limits, a text that is not
  an address. The add-in and the crates compute every one alike, held to
  one golden of 135 cases (VLA.3).

### Known open security items

**Closed this release:** none yet. Standing advice unchanged. The full list
of open items is in `docs/BETA_REARVIEW.md`, in plain words in `README.md`.

## 0.8.1

### What changed

- **For engines and embeddings: a grid an engine steps, `vla_lang::machine`.**
  A game engine keeps a grid in the language's memory under a handle and
  makes four calls of it: load, the rows `frazaro view` and `frazaro
  reflect` print read back into a grid; write, cells and formulas, all or
  none; step, every formula in dependency order with a budget in cells
  that yields and resumes, the previous frame read from a hidden twin of
  each sheet, `Screen.last`; and view, the record with each formula's value,
  or the plane, a byte a cell, kept at the end of each frame for a sheet
  an engine draws that way, so that drawing it is a copy (KERNEL.24).
  A frame of Life on a 320 by 200 Screen, 62,964 formulas, steps in about
  a tenth of a second natively (KERNEL.25).
  Every refusal is named from the catalogue,
  and the language's C surface over the four calls is exported only when
  a build asks for it. The view record gains `row` and `look` rows and
  prints each sheet's own state, which changes nothing a built workbook
  shows, and `frazaro view`'s two refusals now read the same at every door
  (`The grid holds no sheet named Summary; it holds ...`). Frazaro's own
  doors keep the pure function (KERNEL.22).
- **For the command line, the web page and embeddings: recalculation, the
  first slice.** `frazaro calc <file.xlsx|.ods>` computes every formula of
  a workbook in dependency order and prints each cell's computed value
  against the value the file holds, with a verdict: agree, differ, or
  unchecked when there is nothing to compare. The subset computed is chosen
  by measurement, the functions the two public spreadsheet corpora use most
  and the ones a game's rule needs, each with its evidence in the source;
  a function outside it shows `not computed here` with its name, and a cell
  that reads it inherits the label, so nothing is ever claimed that was not
  computed. Excel's own saved values are the oracle, under one stated
  tolerance, fifteen significant digits. `frazaro view` now prints each
  formula's computed value after its formula row, so a viewport can show
  values; `frazaro reflect --functions` counts the functions a workbook's
  formulas call, counts alone, the instrument the subset grows by. The
  mechanism lives in `vla-lang`, so an engine built on the language has it
  without the core; Excel's library registers through its functions seam,
  the kernel's sixth (KERNEL.7; the histogram is KERNEL.6's instrument).
- **For embeddings: the language is a crate of its own, `vla-lang`,
  published to crates.io with this release beside `frazaro-core` and
  `frazaro`, all three at this release's version.** The reader, the macro
  expander, the forms and the head table, the grid with
  the references read out of a formula's text, and the view record now live
  in `vla-lang`, a crate with no dependency, no English, no file format and
  an empty import section when built to WebAssembly; `frazaro-core` depends
  on it and re-exports every path, so nothing an embedding calls moves, and
  the command line and the web page are unchanged. `cargo install frazaro`
  pulls the repository's own two crates and nothing from anyone else. The
  cut comes before recalculation so that an engine built on the language
  never depends on the core (PORT.12).
- **For the command line and for embeddings: `frazaro view`, the view
  record.** A program is translated and built into the sheet model in
  memory, nothing is written, and one window of one sheet is printed as
  the lines a viewport draws from: every sheet, the window and the sheet's
  extent, its gridlines, columns and formats, then each cell's value or
  formula exactly as `reflect` spells it, its format, and the row of the
  sentence that wrote it, so a cell can be traced to its sentence and a
  sentence to its cells. Without `--window` the whole sheet is shown; a
  sheet the program does not make is refused naming the ones it does, and
  a window that is not a rectangle of cells is refused as written. The
  same record comes out of the engine's C surface as `frazaro_view`, for
  a viewport to draw from. Six goldens under `scripts/view/` hold the
  record, and the view of a built workbook's sheets is checked against
  `reflect` of the written file (KERNEL.4, the first projection through
  the kernel's projections seam).
- **For everyone who ships an edition: the distro folder.** What an
  edition of Frazaro consists of beyond the engine, the prelude, the
  phrasebooks in their load order, the dialects, the libraries, the
  examples, the add-in's file name, the page's title, tagline, opening
  sentence and palette, is now one folder with one manifest,
  `distros/english/distro.vla`, naming the files by reference where they
  already are. The web page is built from it, `frazaro prove distros\english`
  proves it whole (one line a book, the total last), and `VlaBuildAddin`
  reads each edition's phrasebook chain from its folder instead of a table
  in the code, so an edition is added by adding a folder;
  `distros/espanol` is the Spanish edition as it ships today. A check holds
  every manifest to one shape and the three readers to one another. The
  page built from the distro is byte for byte the page built before
  (KERNEL.2). `distros/english/README.md` says how to make your own.
- **For phrasebook authors: the sheet helpers, so that sentences about
  sheets can be written.** The runtime gains eight helpers a macro can
  call, each refusing in words before Excel's own error could appear: add
  a sheet after or before a named sheet or last (`VlaAddSheetAt`), copy
  one (`VlaCopySheet`, which hands back the copy's name; Excel's own
  "Data (2)" unless the sentence names it, and a name it asks for is
  checked and must be free before the copy is made), move one
  (`VlaMoveSheet`), rename one (`VlaRenameSheet`; a change of case alone
  is allowed), hide and show one (`VlaHideSheet`, `VlaShowSheet`; hidden,
  never very hidden, and hiding the sheet the program is working on or
  the only worksheet showing is refused), clear one (`VlaClearSheet`), delete
  one (`VlaDeleteSheet`), and ask whether one exists (`VlaSheetExists`).
  The phrasebook carries a macro for each (`add-sheet-at`, `copy-sheet`,
  `copy-sheet-named`, `move-sheet`, `rename-sheet`, `hide-sheet`,
  `show-sheet`, `clear-sheet`, `sheet-exists`, `sheet-count`,
  `sheet-name`), so a raw row on the Frazaro tab can use them today and
  the sentences come with G-TABS. A position is always said in full:
  `"after"` or `"before"` and a sheet's name, or `"last"`. The sheet the
  program was working on is still the one it works on afterwards. A
  program can never copy, move, rename, hide, clear or delete one of
  Frazaro's own sheets (a program tab, the log, an Undo copy) or a
  very-hidden sheet; it is refused by name.
- **`Delete sheet X.` refuses in words where it used to stop with Excel's
  error.** A sheet that is not there, one of Frazaro's own, or the only
  worksheet showing is named in the refusal; the sentence's meaning for any
  other sheet is unchanged, and Excel's confirmation is still not shown.
- **Undo Last Run puts a workbook's sheets back as they were: names, tab
  order, visibility, and the sheet you were on.** Before a Run, Frazaro now
  records every sheet's name and visibility in tab order, and which sheet
  was active, on a hidden sheet of its own beside the Undo copies. Undo Last
  Run, and a Run that stops, put each copy back in its place instead of at
  the end of the tab order, show again a sheet the run hid, hide again one
  it showed, put the tabs back in their order, and go back to the sheet you
  were on; the message names each act: `Shown again:`, `Hidden again:`,
  `Put back in their place:`, `Back on sheet:`. A raw row that renames,
  clears, deletes or adds a sheet is read by the snapshot too, so a renamed
  sheet comes back under its old name with the new name gone. Still outside
  Undo's reach, by choice: a copy Excel named itself, like `Data (2)`,
  stands, and a sheet you made by hand after the Run is never touched. A
  second Undo puts the same state back again. (`U.32`)

### Known open security items

**Closed this release:** none yet. The sheet helpers act only inside the
open workbook: a copy or a move always names the sheet it goes beside, so
neither can make a new workbook, and no helper opens a file or makes a
network call. Standing advice unchanged. The full list of open items is in
`docs/BETA_REARVIEW.md`, in plain words in `README.md`.

## 0.8.0

### What changed

- **A range's median and standard deviation, and an average over the rows
  that match, each in one sentence.**
  - `Set middle to median of range B2:B50.` gives the middle value, or the
    average of the middle two when there is an even number of them. `Put
    median of range B2:B50 into cell B54.` puts it in a cell.
  - `Set spread to standard deviation of range B2:B50 as a sample.` The
    sentence says which standard deviation it means. `as a sample` is
    Excel's STDEV.S, for rows that are some of the cases; `as the
    population` is STDEV.P, for rows that are all of them. The two give
    different numbers, so a sentence that names neither is refused before
    anything runs, and the message shows both. `Put standard deviation of
    range B2:B50 as the population into cell B55.` puts it in a cell.
  - `Set west-average to average of range B2:B90 where range A2:A90 matches
    "West".`, beside the existing sum. A matching row with an empty value is
    left out, as Excel's AVERAGEIF leaves it out, so this is not the sum
    divided by the count: West rows holding 10 and an empty cell average
    10, not 5.
  - `Put sum of range B2:B90 where range A2:A90 matches "West" into cell
    D1.` puts the sum over the rows that match straight into a cell, and
    `Put average of …` the average.
  - A range remembered by a name works too: after `Remember range G2:G41
    as revenues.`, write `Set middle to median of revenues.` or `Set spread
    to standard deviation of revenues as a sample.`, or `Put` either into a
    cell. A program with a step of its own called `median` goes on using
    it.
  - Like `Put sum` and `Put average`, these put the number in the cell, not
    a live formula.
  - When Excel has no answer, the run stops at that sentence, as a lookup
    that finds nothing does, and `Try:` catches it: a median of no numbers,
    a sample of fewer than two, no matching row. For now the message is
    Excel's own, and names the function that had no answer.
- **A formula filled down as far as the data goes, in one sentence.** `Put
  formula "=B2*C2" into cell D2 and fill down to the last filled row of
  column B.` puts the formula in D2 and fills it down to the last row with
  anything in column B, as Excel's Fill Down does: each row gets the
  formula adjusted, so D3 holds `=B3*C3`, and D2's format goes down with
  it. The sentence names the column that says how far, so `… and fill down
  to the last row.` is refused, and the message shows the whole sentence.
  D2 always gets its formula; when column B has nothing below row 2,
  nothing is filled.
- **Automatic calculation turned off and on, and a recalculate, each in one
  sentence.**
  - `Turn off automatic calculation.` and `Turn on automatic calculation.`
    switch Excel's own Automatic setting (Formulas, Calculation Options). A
    long program on a big workbook can turn it off while it writes, and on
    again at the end.
  - While it is off, a formula keeps its old value when a cell it reads
    changes. `Recalculate this sheet.` recalculates the sheet the program is
    on. `Recalculate all open workbooks.` is Excel's F9: it reaches every
    open workbook, because Excel has no way to recalculate just one.
    Turning automatic calculation back on recalculates at once.
  - `Recalculate the workbook.` is refused, and the message shows both
    sentences.
- **A run leaves Excel's settings as it found them.** When a run ends,
  finished or stopped, Excel's calculation, status bar, screen updating,
  alerts and events are back to what they were before it. A program that
  turned calculation off and then stopped used to leave every open workbook
  in manual calculation for the rest of the day, and words it put in the
  status bar stayed there. So a program cannot leave Excel in manual
  calculation: for that, use Excel's Formulas tab, or type the sentence in
  the CLI, where it lasts. If you protected your program's sheet
  yourself, a run now leaves that protection alone.
- **A stop or an Undo removes the sheet the run worked on, when the run
  made it.** On a workbook without the sheet a program works on (its first
  `Work on sheet`, or Output), a run that stopped used to leave that sheet
  behind, empty, and call it "put back as they were before the run". It is
  removed now, as every other sheet a run creates is, and the message says
  so. Undo Last Run does the same.
- **A name can no longer be a word the code Frazaro writes already uses.**
  The code Frazaro writes for your sentences calls some of Excel's words by
  name: `len`, `trim`, `left`, `right`, `round`, `month`, `year`, `day`,
  `range`, `rows`, `columns`, `cells` and a few more. A step, a detail or a
  value given one of those names took Excel's place. A step called `trim`
  changed every `is empty` in its program, and a step called `range`
  changed every cell it named, whether run or interpreted. A value called
  `month` stopped a run where the program also said `month of`, though
  Interpret carried on. Each is now refused before anything runs, and the
  message names the word. A hyphenated name always works: `month-number`,
  `my-range`. A program whose name of this kind never met the word it
  shadows ran fine and is refused now too; rename it the same way.
  `length`, `count` and the other words English reads with `of` are
  unchanged, and `int`, `fix`, `cstr` and the other conversions of Excel's
  programming language join its reserved words.
- **Seven more of those reserved words are refused as names:** `return`,
  `gosub`, `global`, `scale`, `circle`, `decimal` and `longlong`. A program
  that named a value or a step one of these checked clean and then stopped
  at a compile error with no sentence named. It is now refused at Check,
  naming the word, and a hyphenated name such as `return-code` or
  `scale-factor` works as before.
- **Two refusals that never came out right, do.** A `Get <action> using
  ...` sentence standing on its own is refused as a value with nowhere to
  go, with the pointer written for it (`Set fee to get tax using ...`),
  where a slip in the add-in's own code had let it fall to the general
  "Don't understand" instead; and a phrasebook rule written without a
  template is refused in one sentence and leaves the loaded grammar whole,
  where before it quietly misaligned every rule loaded after it until Excel
  was restarted. Both were found by the second implementation's refusal
  golden on its first run against the add-in.
- **`month of`, `year of`, `day of`, `hour of`, `minute of` and `absolute
  of` work under Interpret.** They always worked in a program that runs.
  Interpret stopped at each one, naming it. `Set m to month of today.` now
  gives the same month on both.
- **A figure can go anywhere a value goes, in words.** `median of`,
  `standard deviation of … as a sample` (or `as the population`), `sum`,
  `average`, `largest` and `smallest of range …`, and `last filled row of
  column …` now work inside any sentence that takes a value, the way `sum
  of` always has: `If median of revenues is more than 100, show "high".`,
  `Put median of revenues plus 1 into cell H2.`, `Set gap to largest of
  range B2:B50 minus smallest of range B2:B50.`, `Show standard deviation
  of range B2:B50 as a sample.` Every sentence that worked before works
  the same way. A figure said halfway is refused where it stops, naming
  what it needed: `Set spread to standard deviation of revenues.` says it
  expected `as`, and shows the whole phrase, `standard deviation of ... as
  sample|population`. **What can I say?** lists them under `value`.
- **A step of your own may be named like a phrasebook word.** `To sum of
  amounts:` was refused, because the phrasebook already gives `sum of` a
  meaning. It is accepted now: inside that program, `sum of …` means the
  program's own step, and Check marks the step's row in yellow to say so,
  "OK. In this program, 'sum of ...' means its own sum, not the
  phrasebook's". Other programs keep the phrasebook's. This is so that a
  word the phrasebook gains in a later release can never break a program
  that already had a step of that name. The words Frazaro itself reads with
  `of` (`length of`, `count of`, `first of` and the rest) are still refused
  as a step's name.
- **In Spanish, a figure is a value too.** `Pon la suma de la region B2:B9
  en la celda B10.`, and `el promedio de`, `el mayor de` and `el menor de`
  the same way, over a region written out or over a value (`Si el
  promedio de ventas es 10, …`). The Spanish phrasebook had carried these
  four figures since it was written, with no sentence that could reach
  them.
- **What can I say? files each sentence under its first word.** The
  *Phrasebook* table has three columns now: Category, Template and
  Example. A sentence's category is the word it starts with, so filtering
  Category on `set` shows every `set` sentence. The shapes built into the
  language are filed the same way (`if`, `repeat`, `to`), and the words
  and phrases that fit anywhere a value goes are under `value`. The rows
  that only named a group are gone, and a long template or example wraps
  inside the table instead of running past its edge.
- **For phrasebook authors: a function word can be several words.**
  `(english-function "standard deviation of {x:value} as
  {k:sample|population}" ({k}-standard-deviation-of {x}))` declares a
  phrase: fixed words, then one value (`{x:value}`, or a reference -
  `{r:range}`, `{c:column}` or `{c:cell}`), then at most one closing
  clause of fixed words and one choice of words. The connector is the
  phrasebook's own, so `(espanol-function "la suma de" suma-de)` works as
  `"sum of"` always has. Loading refuses a phrase that would change a
  sentence that reads today (a later word that already follows a value,
  like `plus` or `is`), two phrases with the same words, and a phrase
  whose template drops a word the reader chose.
- **The demonstration phrasebooks all load.** Of the eight dialect files
  beside `english.vla` under `scripts/polyglotta/`, six were refused by the
  add-in the moment they were loaded, each for a defect in the file, not
  in the engine. Esperanto, Latin and German put their general rule before
  the one for today, so `Metu hodiau en la chelon D1.` read `hodiau` as a
  name. The German and French mail rules put `an` and `a`, which the
  engine strips as English articles, straight before the address. The
  pirate file glued a comma to a slot and used three apostrophes, which
  only Excel's `'Q1 Data'!A1` may carry. Each is mended in its own file,
  with a dated note beside the rule: the German mail sentence now reads
  `Sende eine Mail an den Empfaenger "boss@co.com" mit Betreff "Report"
  und Nachricht "Attached.".`, the French `Envoie un courriel au
  destinataire …`, and the pirate `Paint cell C4 red like blood and
  gold.`, `Cry "land ho" from the masthead.`, `Silence the masthead.` and
  `… titled "Report" saying "Attached.".`. `alien.vla` is a library of
  macros a program includes, not a phrasebook, and the conformance runner
  now says so instead of scoring it. English is untouched.
- **For contributors: a DATALOG proof can carry the tables its program
  reads.** None of this ships, and nothing in Frazaro calls it.
  - A proof in `scripts/proofs/datalog.vla` may hold a `(tables ...)`
    clause. Each table is written as an answer is written: a name, its
    header row (or `headless`, for a plain named range), then its rows,
    each cell read as a cell of an Excel Table is. So the 29 DATALOG tests
    that needed a table moved there too, as 26 proofs, and the six that
    accepted any error now name the refusal they expect. The file holds
    124 proofs.
  - The two tests that compare DATALOG with OPTIMIZE and with its own
    integer grounder hand them each proof's tables, so both now answer
    those programs, where before they only refused them alike.
  - `tools/check_proofs.ps1` checks every table without Excel. The clingo
    export passes over a proof with tables until it can state one
    faithfully, so clingo still reads the same 23 proofs.
- **For contributors: `tools/VLA_DiagAXM1.bas` measures a model as
  relations (`AXM.1`).** It doesn't ship, and nothing in Frazaro calls it.
  It reads a workbook you opened read-only and writes nothing into it:
  every sheet's used range as one array, its cells and formulas, the time
  each read takes, and the precedents of ten cells you click. It prints
  counts and times only, never a sheet name, an address or a value. It
  runs from its own blank workbook through Alt+F8, and two controls check
  its counting: a workbook it builds, and Frazaro Sample Data. Its run on
  a real model is `AXM.13`.
- **For contributors: the references inside a formula, read from its text
  alone (`AXM.7`).** `VLA_Refers.bas` reads a formula's text and names what
  it refers to, eleven kinds: a cell, a range, a whole column or row, a
  defined name, a Table column, another workbook, a span of sheets, a
  spilled range, a reference `INDIRECT` or `OFFSET` hides so that no reader
  can know it from the text, and a broken `#REF!`; it spells each as the
  reader's `refers` line does and renders the formula in R1C1 relative to
  its cell, which is how two formulas filled down a column read as one. It
  touches no Excel object, so it runs anywhere the language runs, and it is
  held to a golden of 85 cases the second implementation reproduces. No
  sentence uses it yet; the reader's `refers` lines, below, are its first
  use.
- **A worksheet function defined in a program keeps a minus sign and a
  quote mark.** Before, a `deflambda` whose body negated a lone value, as
  in `(- x)`, lost the minus sign on its way into the formula, and one
  whose text held a quote mark wrote a formula Excel could not read. Both
  are spelled now as Excel reads them: `(-x)`, and a quote mark doubled
  inside the text. No sentence in the phrasebook reaches either case
  today; a phrasebook of your own that compiles a formula may.
- **The second implementation compiles the whole corpus, byte for byte.**
  `frazaro compile program.vla --prelude prelude.vla`, the command-line door
  to the host-free core, reads a VLA program and writes the VBA the add-in
  would write for it, and on the corpus program it writes exactly what the
  add-in wrote: the conformance runner scores the compile golden as passed,
  291,316 characters matched. The core reads the same prelude, the same
  head table and the same message catalogue as the add-in, the last two
  exported from it as data (`core/data/headtable.vla`, `core/data/messages.vla`),
  with a check that fails the day they drift. The door's reference is
  `cli/README.md`: every command with its arguments, output, exit codes and
  refusals, and a tour on the repository's own files. Nothing about the
  add-in you download changes; English in the core is the next slice.
- **The second implementation reads the whole corpus in English, byte for
  byte.** `frazaro translate-vla program.txt --prelude prelude.vla
  --phrasebook english.vla` reads a program written in English with the
  phrasebook and writes the VLA the add-in writes for it, and
  `translate-vba` the VBA; on the corpus program both match what the add-in
  wrote, character for character. `frazaro prove english.vla` runs the
  phrasebook's 482 proofs as loading it in Excel runs them, and passes
  every one, as it does for every other phrasebook in `scripts/polyglotta/`.
  Every refusal the add-in gives a program or a phrasebook written in
  English is held to a golden the add-in itself writes, so the second
  implementation refuses as the first does, in the same words, and `frazaro`
  refuses a missing file in those words too. `frazaro load phrasebook.vla
  --prelude prelude.vla` loads a phrasebook as the Frazaro tab loads one,
  through the same two gates, a `(raw ...)` form needing `--allow-raw` and a
  capability refused always, and reports its counts. The door carries the
  prelude and `english.vla` inside it, byte for byte the repository's and
  held to them by a check, so `frazaro build hello.txt --out hello.xlsx`
  needs no file beside the program; `--prelude` and `--phrasebook` name
  other files, and `--phrasebook english.vla` with no such file beside you
  is the one inside. The two functions a web
  page calls, a program and its phrasebooks in and the VLA or the VBA out,
  are in the core and exported for the browser, and the page is built from
  them: `tools/build_web.ps1` writes `web/index.html`, one file that runs
  from disk. Its rows are the program, in English or in one of the seven
  dialects of its language picker, every phrasebook inside the page; each
  row shows its VLA and the formula it writes, a refusal in words on the row
  it belongs to, and the focused row is Frazaro Lavender, the add-in's own
  colour; the whole VLA and VBA stand in two panes with a Copy button each;
  another phrasebook can be pasted to load after the language's, behind the
  same consent box the add-in asks for a `(raw ...)` form. The rows are last
  on the page, under the phrasebooks, the panes and the workbook strip, so a
  long program grows downward and pushes nothing below it; the page's title
  carries the tagline, and what the page promises (nothing fetched, nothing
  written, nothing executed) stands under it with the core's version and
  size. From this release the page is hosted on GitHub Pages at each
  release, at https://spreadsheet-company.github.io/Frazaro/, the address
  spreadsheet.company/frazaro opens; its one link, the bare address at the
  very top, goes back to spreadsheet.company. Nothing about the add-in you
  download changes.
- **The repository is now a workspace for more than one product; nothing
  about the add-in you download changes.** Frazaro is a language whose first
  implementation is this Excel add-in, and this release lays the ground for
  its second: a host-free core (`core/`, in Rust, built natively and to
  WebAssembly) with a command-line door (`cli/`) and a place for the web page
  (`web/`). `conformance/README.md` is the treaty that holds every
  implementation to the one corpus in `scripts/`: the VBA in `src/` stays the
  reference, and `tools/prove.ps1` scores any other implementation against
  the goldens, the phrasebook proofs and the engine proofs, after proving
  itself on a fake implementation and a mutant. Two new checks: the add-in's
  version and the workspace's must agree (one corpus, one version), and the
  WebAssembly core's import section must be empty, which makes "no network
  call, ever" a fact read off the built file rather than a promise. The
  design is `docs/HORIZON.md`, section 12. When this release began, nothing
  in `core/` or `cli/` did anything beyond reporting its version; the notes
  that follow are what they do now.
- **A workbook from a text file of sentences, with nothing installed.**
  `frazaro build program.txt --prelude prelude.vla --phrasebook english.vla
  --out program.xlsx` reads a program written in English and writes a
  workbook. Its `Frazaro` sheet is the room you know from the add-in: the
  sentences in column B, exactly as written, and OK beside each in column
  C, as Check marks them, on the same lavender and gray. A sentence the
  add-in would refuse is refused here in the same words, and nothing is
  written. The file is built to be the same on every machine: the same
  sentences and the same version give the same bytes, which is what lets
  the repository keep one such workbook as a golden and hold the second
  implementation to it on every push. The other sheets hold what a sheet
  can hold with nothing running: a value or a formula put into a cell, a
  range or rows of a column, on the sheet the program names, and the host
  computes the formulas when it opens the file. A sentence that needs the
  add-in to run, a loop, a message, a value read from a cell, is refused by
  name with the sentence quoted, and nothing is written. A formula whose
  function can return several values, `IFS`, `INDEX`, `FILTER` and their
  kin, is stored the way Excel stores one typed into a cell, so the formula
  bar shows it without the `@` Excel puts on older files. The workbook
  carries its build stamp, a defined name `Frazaro.Build` holding the
  version and the fingerprint of the sentences and every file used, and
  `frazaro rebuild program.xlsx --prelude prelude.vla --phrasebook
  english.vla` reads the sentences back out of the workbook, builds it
  again and says whether the file is still exactly that build: `This
  workbook was built from these 9 sentences by Frazaro 0.8.0: yes.`, or no
  with the reason. And `frazaro build program.txt --into model.xlsx --out
  model-with-sheets.xlsx` adds the sentences' sheets to a workbook of your
  own: the workbook's own sheets, strings, styles and calculation chain
  are copied byte for byte and are never written to by a sentence (one
  that tries is refused by name, with the line), the new sheets' formulas
  read the workbook's cells and names as usual, and the host computes them
  when the file opens. The web page has the same builder behind a button:
  type the sentences and *Download as .xlsx* turns Frazaro Lavender the
  moment the workbook is ready and hands it to you, with its byte count
  and SHA-256 beside the button, the same bytes `frazaro build` writes
  for the same sentences, and `frazaro rebuild` says yes to the download
  as to the file. The add-in you download is unchanged.
- **A workbook read back as relations, with nothing installed.** `frazaro
  reflect model.xlsx` prints what the file holds, one line each: every sheet
  with whether it is hidden, every defined name with what it refers to,
  every Table with its sheet and range, then, sheet by sheet and cell by
  cell, every cell's value as the file holds it and every formula's text as
  the formula bar shows it. It reads the file and never opens Excel, so it
  runs on a machine with no Office at all, and the order never changes, so
  two readings of one file compare line for line. `frazaro reflect
  model.xlsx --counts` prints counts and times alone, one line a sheet and
  one for the workbook, for measuring a model whose contents must not leave
  the machine. A file that is not a workbook, or a part this version does
  not read, is refused by name. After each formula come the cells, ranges,
  names, Tables and other workbooks it refers to, one line each, with
  `INDIRECT` or `OFFSET` named where no reader can know the target from the
  text, and a link to another workbook named by its file. `frazaro reflect
  model.xlsx --cone Model!B9` sizes a cell's cone through names and Tables
  and across sheets, which Excel's own Trace Precedents cannot, as counts
  alone. `frazaro diff old.xlsx new.xlsx` prints what changed between two
  workbooks, read from the files: the sheets in one alone, the names and
  Tables that differ, then cell by cell what changed with the old and the
  new side by side, a formula shown with the value the file holds for it,
  so that a formula typed over by a constant, a repointed name or a sheet
  gone hidden each read as one line; two files that hold the same print
  nothing. `frazaro audit model.xlsx` prints where a workbook's risks are,
  read from the file: a constant typed over a column of formulas, with the
  formula its neighbours would have put there; a formula inconsistent with
  its neighbours; a name nothing refers to; a reference to an empty cell; a
  hidden sheet; a link to another workbook, one finding a line, and nothing
  when there is nothing to report. These are the questions internal audit
  runs by eye, answered with no Excel on the machine; `--counts` gives the
  six counts alone for a model whose contents must not leave it. All three
  read an OpenDocument spreadsheet (`.ods`) as they read an `.xlsx`, a
  formula from either file printed as the formula bar shows it, so that
  `frazaro diff model.xlsx model.ods` says exactly what one format holds
  that the other cannot, and nothing else. The web page reads a workbook
  too: pick a file, `.xlsx` or `.ods`, in its Reflect pane and its
  relations, its audit, or what changed from an earlier copy print there,
  read in your browser and sent nowhere.
- **The core and the command-line door are Rust crates, published to
  crates.io with this release.** `frazaro-core` is the host-free language,
  built natively and to WebAssembly, and `frazaro` is the door, each at this
  release's version and never at one of its own: a check holds the add-in's
  version, the workspace's and the door's exact pin on the core to one
  string. Once the crates are up, `cargo install frazaro` builds the door on
  any machine with a Rust toolchain, with no file beside it: the door
  carries its own copies of the prelude and `english.vla`, held byte for
  byte to the corpus by a check, so `frazaro translate-vla program.txt`
  with no flags reads the program as the add-in does. The core's four data
  tables live inside its crate for the same reason. Each crate's page on
  crates.io is its README, written for a first-time visitor, and the
  licence of the door is `Apache-2.0 AND MPL-2.0`, since the phrasebook it
  carries is MPL-2.0 per file. Nothing about the add-in you download
  changes.
- **A formula that would reach outside the workbook is refused before it
  is written.** `Put formula "=WEBSERVICE(""https://…"")" into cell B3.`
  now stops at that sentence, on both Run buttons, in `frazaro build` and
  on the web page, naming the function and the cell, with nothing
  written. The same for `FILTERXML`, `HYPERLINK`, `RTD`, `IMAGE`,
  `STOCKHISTORY`, the Excel 4.0 macro functions that start a program or
  call a DLL (`CALL`, `REGISTER`, `EXEC`, …), a DDE link
  (`=cmd|'/c …'!A0`), and the functions Google Sheets and LibreOffice Calc
  would use to fetch from the web if the workbook were opened there.
  Every other formula is written exactly as before. A formula that holds
  one of those words inside quotes, or as a sheet name, is written, since
  it calls nothing. A program that needs one of these functions has no
  way to write it in this version; that door is the permission work
  (SEC.7), still to come.
- **The engine's core is declared a kernel with five seams, for
  contributors.** `CONTRIBUTING.md` names what the core holds and never
  holds, the five ways a feature enters (a phrasebook, a library of
  sentences, an engine, a format or host, a projection) and the oracle each
  must pass; `MAINTAINERS.md`, new at the root, maps the paths to them and
  names the contract files. A new check, `check_kernel_boundary.ps1`, holds
  the core to the rule: it bakes in exactly its four data tables, and no
  English sentence or sentence rule enters it outside a test beyond the
  pinned exceptions the check names. Nothing a user types or sees changes.
- **For readers: where this is going, written down.** Three documents
  joined `docs/` and `web/` this release, none of them a promise.
  `docs/SINGULARITY.md` is the summit, a spreadsheet that answers a manager
  as an analyst would, deterministically, with a proof beside each answer,
  and the road there in seven stages; the roadmap's Singularity line is the
  steps picked up. `docs/HORIZON.md` is the horizon past it, marked idea by
  idea as mathematics that exists, engineering, or fiction, with the design
  of the host-free core in its twelfth section. `web/CALLOSUM.md`, beside
  the web page, is the sitting that scoped the page's growth into a
  two-pane spreadsheet whose grid is only a view of the sentences, and the
  roadmap's KERNEL line is its steps; the eighteen standing decisions
  `SD-20` to `SD-37` that bind that interface are in the roadmap's register
  with their reasons in the rear-view.

### Known open security items

**Closed this release:** SEC.15, above - formulas a program writes are
screened, and one that reaches the network, another program or a link to
one is refused by name. The other new sentences read the cells they
name and write only the cell a `Put` names, or for a fill down that cell
and the ones below it in its column; a recalculate runs only the formulas
already in the open workbooks, as F9 does; none opens a file or makes a
network call. Standing advice unchanged. The full list of open
items is in `docs/BETA_REARVIEW.md`, in plain words in `README.md`.

## 0.7.1

### What changed

- **A formula into many cells, and a range's figures in one sentence.**
  - `Put formula "=B2*C2" into range D2:D50.` writes the formula into every
    cell of the range. Write it for the first cell; the cells below get it
    adjusted, the way Fill Down adjusts it, so D3 gets `=B3*C3`.
  - When the last row is known only as the program runs: `Set last-row to
    last filled row of column B.` then `Put formula "=B2*C2" into rows 2 to
    last-row of column D.` (`through` works too). If there are no data rows,
    nothing is written, so the header row stays as it is.
  - `Set top to largest of range B2:B50.` (or `smallest`), without
    remembering the range first.
  - `Put average of range B2:B50 into cell B51.` (or `largest`, `smallest`),
    beside the existing `Put sum of range …`. The cell gets the number, not
    a live formula; for one that recalculates, use `Put formula
    "=AVERAGE(B2:B50)" into cell B51.`
  - `Set blanks to count of empty cells in range A2:A50.` and `… count of
    filled cells …`. A cell whose formula shows nothing counts as both, as
    Excel's own COUNTBLANK and COUNTA count it.

- **`contains`, `does not contain` and `starts with` now give the right
  answer under Interpret and Run.** Before, when you pressed **Interpret and
  Run**, `If cell A1 contains "x", …` never ran its sentence, `… does not
  contain …` always did, and `… starts with …` almost never matched.
  **Compile and Run** was always right. The two now agree, and both still
  ignore capitals. If you ran a program that uses one of these conditions
  with Interpret and Run, run it again.
  - In the middle language: under Interpret, `(msgbox …)` now takes its
    buttons and title and gives back the button pressed, `(inputbox …)`
    takes its title and default, and a built-in given the wrong number of
    values is refused by name instead of quietly using some of them.

- **A word shaped like a cell is no longer taken as a name.** `Set A1 to 5.`
  used to keep 5 under a name `a1` and leave cell A1 empty, and `Put A1 plus
  B1 into cell C1.` read two names that were never set. Both are now refused
  before anything runs, and the message says what to write: `cell A1` for the
  cell (`Put 5 into cell A1.`), or a name that is not shaped like a cell
  (`q1-total`). A word is shaped like a cell when it is one to three letters
  and then digits: `A1`, `q1`, `fy24`. Sheets, tables and pivots may still be
  called `Q1`. If one of your programs used a name like that, rename it.

- **A refusal shows its first character again.** A message that begins by
  quoting a word, such as `'seek' is a reserved word …`, appeared in column C
  as `seek' is a reserved word …`: Excel hides an apostrophe at the start of
  a cell. Every message now shows exactly as written, and so does the log
  that **Copy Diagnostic Report** copies.

- **Replace changes values, and never a formula.** `Replace "N/A" with 0 in
  column C.` used to be Excel's own Find and Replace, which also rewrites the
  text inside formulas: replacing "A" with "B" in a column could quietly
  turn `=A1*2` into `=B1*2` and point it at a different cell. Now it changes
  only the values you typed, and formulas are left exactly as they were.
  `"N/A"` replaced by 0 still becomes the number 0. To change formulas, say
  so: `Replace "Sheet1" with "Data" in the formulas of range B2:B20.` (or `of
  column D`). Both work on a whole sheet too: `Replace "2025" with "2026" on
  this sheet.` or `… in the formulas on this sheet.`

- **Split a column.** `Split column C by "," as text.` keeps the first piece
  in C and puts the rest in D, E and so on. Every piece stays text, so
  "0042" keeps its zeros. `Split column C by "," reading numbers.` makes a
  plain number like 42 or -3.5 a number and keeps everything else as text.
  Neither ever turns "3/4" into a date, and the sentence must say which one
  you want. A split never writes over anything. If a cell the pieces need
  already holds something, nothing changes and the message names that cell,
  so you can clear it or insert columns first.

- **Find text in a range, and count it.** `Set r to the row of the first
  cell in range A1:D50 containing "total".` (or `the column of`, or `in
  column B`) gives a row or column number you can use with `column number …
  row …`, or 0 when nothing matches. `Set n to how many cells in range
  A2:A99 contain "late".` counts them. Both find text in any case, just as
  `If code contains "late"` does, and a `*` or `?` is just that character.
  To ask first: `If range A1:D50 contains "total", …` or `If column C does
  not contain "x", …`.

- **DATALOG and SQL group text exactly, the way they match it.** A DATALOG
  `count`, `sum` or `textjoin`, and a SQL `GROUP BY`, used to put "Bob" and
  "bob" in one group, although a join, `DISTINCT` and `=` always told them
  apart. So a count could say 2 where only one row belonged to Bob, and a
  `textjoin` could list the same value twice. Now each spelling is its own
  group, as in SQLite. If one of your questions groups text that differs
  only in capitals, its answer changes, so check it.

- **For contributors: DATALOG's tests are proofs now, and a second solver
  checks them.** None of this ships, and nothing in Frazaro calls it.
  - `scripts/proofs/datalog.vla`: 94 DATALOG tests, moved out of
    `VLA_Tests_Query.bas` and written as the programs they are, each beside
    the answer it must give. Every row is named, and every refusal is named
    by its message id, where many of the old tests accepted any error at
    all. `TestDSLs` runs them.
  - `tools/proofs_lp.ps1`: writes each proof it can translate as a program
    for clingo, the answer-set solver used by hand as a reference, so an
    answer is also checked by software written elsewhere. It never runs
    clingo and makes no network call. clingo agreed with all 23 proofs it
    can read today.
  - `tools/check_proofs.ps1` (new): checks the proof file without Excel, and
    fails when the clingo files fall behind it.

### Known open security items

**Closed this release: Replace could create a formula.** Excel's own Replace
enters every cell it changes again as if you had typed it. A value that ended
up starting with `=` became a live formula, which could reach outside the
workbook, the way a formula in a downloaded file can. Every other value
Frazaro writes had long been kept as text in that case. Replace now works the
same way: a changed value that would start with `=`, `+`, `-` or `@`, and is
not a plain number, is kept as text. Splitting a column follows the same
rule. Finding and counting only read. Standing advice unchanged. The full
list of open items is in `docs/BETA_REARVIEW.md`, in plain words in
`README.md`.

## 0.7.0

### What changed

- **Your SOP can stay exactly as it is. Put `<Frazaro>` on a line above the
  part Frazaro should run and `</Frazaro>` on a line below it, and Frazaro
  reads only that part.** The title, the purpose, the notes for people and
  the revision history stay as you wrote them, with no `#` needed anywhere. A
  document can have several tagged sections; one left open at the end runs
  to the end of the document; and a document with no tag is read from top to
  bottom, exactly as before. The opening tag can carry more.
  `week="Week 39"` is a value the section writes as `{week}`, filled in as
  the document loads, so running it for another week means changing it in
  one place. Anything in parentheses is a note for people. `0.7.0` says the
  section needs this Frazaro or later, and `espanol` that it is written for
  the Spanish phrasebook. A tag Frazaro cannot read is refused with its file
  and line before anything loads, and the program on your sheet stays as it
  was. If you load a whole SOP with no tag and its first check fails, the red
  row now says how to add one. The new sample **`00 Weekly Expense
  Reimbursement`** (`.docx` and `.txt`) is an ordinary SOP with two lines
  added, and `examples/README.md` now starts there.

- **Messages point you at the ribbon, never at VBA.** When Frazaro cannot
  read a sentence, it used to suggest printing a list in VBA's Immediate
  window, and it named a Known Sentences button the ribbon no longer has; it
  now says to press **What can I say?**. Seven other messages that sent you
  into VBA now say what happened in plain words, or name the button that
  helps. If you do know VBA, `docs/IMMEDIATE.md` lists the commands.

- **Questions that follow a chain — "who reports-to Alice directly or not" —
  are several times faster, and answer exactly what they answered before.**
  Two things were costing the time. The first is the sillier one: to work out
  which rows of a table a rule cares about, Frazaro was creating a small
  scratch object for *every single row*, even when the rule cared about all of
  them and the scratch object never rejected anything. It now works out what a
  rule is actually asking once, and where a rule asks for everything it simply
  uses the table as it stands instead of copying it row by row. The second is
  that a question about one person used to build every connection between
  every pair of people first, and only then narrow down to the person asked
  about; where it can be done without changing the answer, the person's name
  is now pushed into the search before it runs, so the connections nobody
  asked about are never built. Measured on the same org-chart questions as
  before, on the same machine: a chain of a hundred people **4.1 seconds to
  0.5**, and an organisation of three thousand **11.3 seconds to 0.3** — the
  same answers, thirty-six times sooner. Chains of 250, 500 and even 1,000
  people, which were previously too slow to be worth attempting at all, now
  finish in 1.4, 3.7 and 10.2 seconds.

- **Ordinary questions got faster too, which was not the point.** The scratch
  object above was created on every row of every table any rule read, so this
  was never only about org charts. A plain "which bill is big" over ten
  thousand rows went from **3.8 seconds to 0.3**. Counting and list-making
  questions gained the same way.

- **A hundred thousand rows, answered in under four seconds.** This is the
  one worth stopping on. The previous release could scan ten thousand rows in
  about four seconds, and put a hundred thousand at roughly thirty-eight —
  comfortably past the point where a spreadsheet feels broken. A hundred
  thousand rows now answers in **3.7 seconds**, with all 49,001 matching rows
  correct. That is measured, not projected: it is the size Frazaro's own
  scale testing was designed around a fortnight ago and could never actually
  reach. It is still the largest size anyone has asked a question at, so
  treat it as the edge of what is known rather than the edge of what works —
  but the edge moved by a factor of ten.

- **Nothing about any answer changed, and that is the part that was tested
  hardest.** The narrowing is only applied where it provably cannot be seen:
  Frazaro checks that every other part of the program already asks about the
  same person, that the relation being narrowed is not itself what the cell
  shows, and that the person's name is not used anywhere it would be read as a
  value rather than a name. If any of those is not true, it does the work the
  long way. Fifteen worked examples with their answers written out by hand
  were used to prove it before any of it went into Excel, and 190 test
  programs are required to give the same answer through two different engines.
  On the machine this was measured on, every one of the questions above was
  checked against its expected answer before it was timed, at every size.

- **The CLI remembers what you ran.** In the Frazaro CLI, **Ctrl+Up** brings
  back the command before, and the one before that, and **Ctrl+Down** walks
  forward again to whatever you were in the middle of typing, which is kept
  while you look back. A command is kept *before* it runs, so one that
  Frazaro refused is there to fix rather than to retype from memory. Type
  `history` to list the last twenty with their numbers (`history 50` lists
  fifty), and `!7` to put number 7 back in the box without running it. The
  history carries over from one Excel session to the next, in a file of
  your own - `history.txt`, in `%APPDATA%\Frazaro` - and never in your
  workbook: what one person typed at their console is not something a
  workbook they send on should carry. A command that mentions a password,
  a secret, a token, an API key or a credential is kept only until Excel
  closes, and is never written to that file. The **Clear History**
  button, or **Ctrl+Shift+Delete** from the keyboard, forgets them all,
  and the file with them, after asking, since that cannot be undone.

- **The CLI shows what came back.** Along the bottom of its window, under
  the box, the CLI now keeps a transcript: each command after a `~`, then
  whatever it printed, whatever Frazaro had to say about it - a refusal is
  written there in full, in its own words, instead of in a dialog you have
  to dismiss - the answer, when it worked one out, and how it ended: `OK`,
  `Failed` or `Translation failed`, with the time. `(* 6 7)` answers
  `= 42`. The last three answers are there to use in the next command, the
  way every Lisp listener has had them since the 1970s: `*` is the last,
  `**` the one before, `***` the one before that, so `(* * 2)` doubles the
  last answer. The transcript lasts until Excel closes and is never saved
  anywhere: it holds values from your own workbook. Type `clear` to empty
  it; the history is kept.

- **The CLI's window is simpler, and all of it works from the keyboard.**
  **Run** and **Clear History** sit above the box, each naming its keys:
  **Ctrl+Enter** runs, and **Ctrl+Shift+Delete** clears the history, after
  asking. **Esc** closes the window from anywhere in it, as its X does. The
  example the box opens with starts out selected, so the first thing you
  type replaces it, and its opening comment lines say which keys do what.
  A VLA command may now begin with blank lines or `;` comment lines, as
  that example does; before, either sent it to the English reader, which
  refused it.

- **`OPTIMIZE` makes choices.** Until now it could only check a schedule
  you already had. Now it builds one. Write who may work which shift, how
  many each shift needs, and the rules no schedule may break, and
  `OPTIMIZE` answers with the first schedule that breaks none. How many
  can be exactly so many, at least, at most, or between two numbers, each
  written in or read from a column of your own table, or left open, as
  for the extras a customer may or may not add. Several counts can cover
  the same rows, so "ten on every shift", "a senior on every night" and
  "at most five shifts a week" hold together. It fills your first shift
  first, and takes your rows in the order your tables list them.
  `OPTIMIZE_STATUS` says why this is the answer, and how much searching
  it took: with nothing to make as small or as large as possible, every
  schedule that breaks no rule is as good as another, and this is the
  first of them.
  - **When there is no schedule, it says so and says why.** That is
    either the rules that cannot all hold together, by number, leaving
    out any rule that plays no part, or the arithmetic that rules it out
    before anything is tried: "7 guests, and 2 tables of 3 seat at most
    6". A rule no choice could meet is listed row by row by
    `OPTIMIZE_VIOLATIONS`.
  - **How hard it may try is yours to set, in the rules themselves:**
    `(effort quick)`, `normal` or `thorough`, or a number. It is counted
    in work rather than seconds, so a workbook answers the same on a
    fast machine as on a slow one. If the effort runs out first, it says
    there may still be a schedule rather than claiming there is none. And
    a search inside a formula is stopped after ten seconds whatever its
    effort says, and the answer tells you that is what happened. The three
    levels are set on a real roster of 50 people over four weeks. There,
    `thorough` is about a second of searching, which with everything else
    stays under the two seconds a formula may take. `normal`, the default,
    is a tenth of that, and `quick` a tenth again.
  - **A four-week roster is answered in under a second.** It has 50
    people and 84 shifts of ten, with a day's leave for each person every
    week. There is a senior on every night, nobody works more than five
    shifts a week, and nobody works two in a row. `OPTIMIZE` finds the
    first schedule that breaks none of that in three-quarters of a second,
    without taking back a single choice. With one more person needed on
    every shift, it finds none within any of the three efforts, and says
    there may still be one.
  - **It lays out the possibilities much faster.** Before choosing, it
    has to spell out every possibility and every rule that could forbid
    one, and it now does that a new way, on numbers instead of on the
    text in your cells. A roster rule that took nine seconds (9.2) now
    takes about half a second (0.56). It is checked against `DATALOG`
    itself on every rule of 192 test programs, row for row, every time
    the tests run.
  - **A program too big for a cell is refused before the work is done,
    and it says which rule and how big.** A formula lays out at most
    100,000 rows of possibilities, and at most 50,000 in any one step.
    Each step is counted before a row of it is made, so a rule that
    would pair 18 million rows is refused having made none of them.
    Laying a program out right up to that limit was measured at under a
    fifth of a second. The refusal names the rule, the rows it would
    make and why - "the 300 rows of 'pick' share no name with the 300
    before it, so every one pairs with every one". A rule is worked
    through from its smallest part, whatever order you wrote it in. That
    is what lets "never two shifts in a row" fit at the size of a real
    four-week roster: written the obvious way round, it would pair
    352,800 rows in one step.
  - **What a cell refuses, a command runs.** Select the cell and choose
    Frazaro > Logic Engines > Optimize Selected Cell, or write
    `Optimize cell C1.` in the console or in a program you Interpret. The
    cell's own rules and Tables run again, with no ten-second limit and
    room for 500,000 rows in a step, and Esc stops it. The answer lands
    as values on a new sheet named after the cell, with its status above
    it, and nothing on your sheets is overwritten. A cell's size refusal
    now ends by pointing here, and a program still too big for a command
    is refused in the same words, saying "a command". A compiled program
    cannot run the command, since the OPTIMIZE engine does not travel
    with it, and Compile says so by name.
  - **Not yet:** "as few as possible" and "as many as possible"
    (`minimize`, `maximize`), preferences, staying close to last month's
    roster, a rule that reads what is being chosen, and a count of it
    inside a rule. Each is refused in words that say so, and the last two
    say what works today: a condition on chosen rows written as a rule no
    schedule may break, and a limit on how many written as another count
    over the same rows, as "at most five shifts a week" is.

- **One message's dash is a plain hyphen now, like every other message's.**
  The refusal of a stray `Done.` or `Otherwise` - "is there a stray 'Done.'
  or a missing block?" - was the only message whose words held a character
  outside plain ASCII, which Frazaro's code is not meant to contain.

- **Text can be tidied where it stands.** Five new sentences change the text
  in a range, or in a whole column, with no helper column and no formula:
  `Make range A2:A50 upper case.` (or `lower case`); `Capitalize each word in
  column B after any space.`, or `after any non-letter`, which is Excel's own
  PROPER - "o'neil" becomes "O'Neil" and, as in Excel, "don't" becomes
  "Don'T" - and the sentence says which, so nothing is guessed; `Remove extra
  spaces from column A.`, which is Excel's TRIM and also counts the
  non-breaking spaces that text pasted from the web is full of; and `Remove
  non-printing characters from range A2:A50.`, which is Excel's CLEAN, so
  tabs and line breaks inside a cell go. Only text changes. Numbers, dates,
  formulas, errors and blank cells are left exactly as they were, and text
  stays text: a code like " 00123 " keeps its zeros when trimmed instead of
  becoming the number 123, and "true" in capitals is still the word TRUE.

- **"Replace ... with ... in range" means the same thing every time.** Excel
  remembers the last settings its Find and Replace used - whether to match
  the whole cell, whether capitals matter - and quietly reuses them when a
  program does not say. So the same Replace sentence could change text
  anywhere in a cell one day and only whole cells the next: after someone
  used Ctrl+H, or even after an earlier sentence in the same program looked
  something up with `row of ... in column ...`. It now always matches
  anywhere in a cell, in any case, which is what it did for anyone who never
  changed those settings.

- **Pieces of text can be taken apart and put together in a variable.**
  `Set part to the text before "-" in code.` (or `after`, or `the text after
  the last "."` for a file's extension) finds its marker in any case, just as
  `If code contains "-"` does, and stops with a plain message naming the text
  when the marker is not there, rather than carrying on with a wrong value.
  `Set prefix to the first 3 characters of code.` counts every character, not
  only letters. `Set code to id padded on the left with "0" to 5 characters.`
  turns 42 into "00042", and never cuts a longer code short. `Set names to
  range A2:A9 as one list.` gives "a, b, c" (or `separated by "; "`), row by
  row, skipping blank cells, each cell's value rather than its display. And
  everything the new cell sentences do can be done to a value too: `Set tidy
  to name with extra spaces removed.`

- **A Run that stops puts its sheets back, and says where it stopped.** When
  a program stops part-way - a sentence refuses, or something goes wrong
  that no `Try:` catches - Frazaro now puts back what Undo Last Run would
  have: the Output sheet and every sheet the program names, as they were
  before the run, and removes any of those the run had created. Then one
  message says which line stopped it and quotes the sentence, gives the
  reason, and lists what was put back; the row is marked "Stopped here" on
  the program sheet. So a stop at step 50 of 100 no longer leaves the first
  49 done. What a program did outside those sheets - a file it saved, an
  email it drafted - stays as it is, and the message says so. This works
  the same whichever way the program runs. Before, Interpret's stop gave
  only the reason, with no line, and Compile and Run's labelled Frazaro's
  own refusals "Excel says".

### Known open security items

**Closed this release:** nothing. The query changes above are speed only: the
same questions, over the same tables, giving the same answers, with no new
capability and no new file or network access. `OPTIMIZE`'s choosing is new,
and with its command it is the one new thing a workbook can ask Frazaro to
do. A formula reads only the tables it names, writes nothing and calls
nothing outside Excel. Its search stops at the effort its own rules allow,
or after ten seconds of searching, whichever comes first. Laying out a
program's possibilities is bounded too: past 100,000 rows, or 50,000 in one
step, a formula refuses it before doing more. The command - the Optimize
Selected Cell button, or the sentence `Optimize cell C1.` - runs a cell's
own `OPTIMIZE` formula again: it evaluates only that formula's own
arguments, allows 500,000 rows in a step, has no ten-second limit and
stops on Esc. It writes one new sheet of values, never a formula, and
overwrites nothing; a refusal, or Esc, writes nothing. The part of a
program that is plain `DATALOG` - its facts and ordinary rules - is not
bounded yet, just as a `DATALOG` question is not.
The CLI's history is new. It is written to one file of
your own, `%APPDATA%\Frazaro\history.txt` - the first file Frazaro keeps in
your profile - and never into a workbook; nothing in a workbook can read it or
ask for it, and a command in it only ever comes back into the CLI's box, never
runs by itself. A command that mentions a password or another secret is not
written to it at all. The CLI's transcript is kept in memory only, while Excel
is open, and written nowhere. Nothing in any of this makes a network call.
The new text sentences change only cells that already hold text, in the range
or column the sentence names, and never write anything that becomes a formula:
text that would start with `=`, `+`, `-` or `@` is kept as text, the same
guard every value Frazaro writes already has. The sentences that work on a
value only read: a range as one list reads the cells the sentence names and
writes nothing.
A Run that stops puts back only the sheets its own snapshot copied before it
began, by the same steps Undo Last Run has always taken; it reaches no other
sheet, workbook or file.
Standing advice unchanged. The full list of open items is in `docs/BETA_REARVIEW.md`,
in plain words in `README.md`.

## 0.6.2

### What changed

- **Safety fix: loading a Word document could close one you had open, losing
  unsaved edits.** If Word was already running, Frazaro used to borrow it —
  and asking Word to open a file it *already had open* gives back the document
  you are working in, not a copy. Frazaro then closed it, and anything you had
  not saved went with it. That was most likely to happen in exactly the
  situation it is worst: editing a procedure in Word, then pressing **Reload
  Instructions**. Frazaro now starts its own copy of Word, hidden, for the
  moment it takes to read the file, and closes it afterwards. It never changes
  a setting in the Word you are using, never closes a document you have open,
  and never leaves one behind. Two consequences worth knowing: loading a Word
  document now takes a second or two longer - the status bar says what it is
  doing while Word works - and Frazaro reads the file **as saved**, so save in
  Word first, then Reload.

- **Frazaro now says why it cannot read a file, instead of showing a
  programmer's error or quietly loading nothing.** Five new messages, in plain
  words: Word is not installed or will not start; you are on a Mac, where
  Frazaro cannot drive Word (save as `.txt` instead); the document holds no
  text Frazaro can read — a scan or a page of screenshots is a picture of
  text, and there is no OCR; the file is protected by a password, which
  Frazaro never asks for (remove it in Word and save again); and the file is a
  PDF. Each one leaves the procedure already on the sheet untouched, which the
  message says — before this, a document with nothing readable in it would
  clear your program and leave a single empty row where it had been.

- **A password-protected Word document no longer freezes Excel.** Word asked
  for the password on a window nobody could see, so Excel simply stopped.
  Frazaro now tells Word not to ask, and refuses in words instead.

- **PDFs are refused by name, and the reason is not a shrug.** Frazaro was
  going to read PDFs through Word's own PDF conversion. Measuring that
  conversion on our own sample procedures stopped it: a PDF does not store
  lines and paragraphs, only marks on a page, so Word rebuilds them by
  measuring gaps — and it drops the blank line that ends an indented block.
  That silently changes what a procedure *does*, while every line still passes
  Validate: one of our samples came back with three steps swallowed into a
  loop that would have run them twenty times. It also joins steps that sit
  close together, about once a page. So Frazaro refuses a `.pdf` and tells you
  the way round it — open it in Word, save as `.docx` or `.txt`, load that —
  along with what to check, because that same conversion is the one you will
  be running by hand.

- **A question can read another formula's spilled answer as a table.**
  If a formula spills a table with a header row (a `FILTER`, a `VSTACK`,
  or another `DATALOG` question), give that spill a name in Name Manager,
  with `Refers to:` set to the spill's reference, for example
  `=Sheet1!$D$1#`. Then pass the name to `DATALOG`, `SQL` or `PROLOG`. The
  first row is read as column names, so a rule can say "Schedule lists the
  person as Name", and the name keeps working as the spill grows or
  shrinks. This is what the coming `OPTIMIZE` needs: one search, read by
  as many questions as you like. Excel Tables and ordinary named ranges
  work exactly as before, including a named range that covers only part of
  a spill. You are told in words, rather than getting a wrong answer, when:
  a spill has no name (the message gives the exact `Refers to:` text to
  type); two names point at one spill; or the first row looks like data (a
  number, a blank, TRUE/FALSE or an error), or has two columns with the
  same name. The last guards against a `SEQUENCE` or a `FILTER` over a
  Table's rows losing its first row as "headers". A reference such as
  `D1#` to a cell that is not spilling now says that it arrived as an
  error, not that it is "not a range". Tested live, fourteen checks each on
  a fresh sheet: one `DATALOG` answer read by a second question by its
  column names, the name following a spill as it grew, `SQL` and `PROLOG`
  reading the same spill, every refusal above appearing in the cell with
  its cell named, and a plain named range reading exactly as before. The
  new tests all pass, and every existing suite gave the same counts as
  before.

- **`OPTIMIZE` exists, and so far it answers exactly what `DATALOG`
  answers.** The new function is the first piece of the optimizer: for a
  program of facts, rules and one question it *is* `DATALOG`, the same
  engine under a different name, and it spills the same table with the same
  header row. That sounds like nothing and is the foundation for
  everything: the thousand-odd checks that already prove `DATALOG` right
  now also run through `OPTIMIZE` and must give identical answers, so
  nothing the optimizer adds later can quietly change what a question
  already answers. `=OPTIMISE(...)` works too, for anyone who spells it
  that way. A companion `=OPTIMIZE_STATUS(...)`, given the same arguments,
  says in words how good the answer is — today, always "proven best: this
  program makes no choices, so it has exactly one answer and nothing was
  searched", because with nothing to choose there is nothing to search.
  Asking the same question in two cells only works it out once.

  **The words you will write are settled now, before anything uses them.**
  You can already type a choice (`choose-exactly`, `choose-at-least`,
  `choose-at-most`, `choose-between`, or `choose-any` for "each one, in or
  out"), a hard rule (`require` and `forbid`), a preference with an
  optional weight (`prefer` and `avoid`), a goal (`minimize` and
  `maximize`, and the British spellings; the order you write them in is
  the order they matter), the schedule to stay close to
  (`fewest-changes-from`), and how hard to try (`effort quick`, `normal`,
  `thorough`, or a number). Each one is read, checked for shape, and then
  refused in a sentence that says plainly that this version makes no
  choices and points you at the answer it *can* give. So nothing you write
  today has to be rewritten when the searching arrives: the spelling is
  the same spelling. Write `choose` on its own and it tells you the five
  words that work. Write a shape wrong — a count that is not a number, a
  range the wrong way round, a word where a row belongs — and it says
  which, rather than guessing.

  Two details worth knowing now, because they decide what your other
  formulas can do. When there is no valid answer, the cell will spill its
  **header row with nothing under it** rather than a word like "None", so
  a `FILTER`, a `COUNTIFS` or a second question reading it sees zero rows
  and nothing breaks; the words live in the status cell, never in a row
  where they would be counted as data. And a genuinely unreadable program
  still shows readable `#OPTIMIZE!` text, where breaking those readers is
  the right thing to do.

  Tested with three hundred and twenty-one new automated checks, and then
  by hand in a live workbook: fourteen numbered steps, each on its own
  fresh sheet, covering the same program answered identically by
  `=DATALOG(...)` and `=OPTIMIZE(...)`, the British spelling, the status
  cell, every one of the six forms refused in its own words, the
  header-row-and-nothing-under-it answer read by a `ROWS()` beside it, one
  `OPTIMIZE` answer read back by a second `OPTIMIZE` question through a
  Name Manager name, and a table cell holding `Zoë`. The automated total
  includes every existing `DATALOG` test program re-run through
  `OPTIMIZE` and required to give an identical answer — that is what makes
  "the same engine" a measured claim rather than a description. Every
  other suite reports exactly the counts it did before.

- **`OPTIMIZE` now checks your rules against your data, and tells you
  which rows break which rule.** Write `(forbid ...)` or `(require ...)`
  beside your facts and rules and the cell no longer says "not yet" — it
  answers. Nothing is being searched for: with no choice to make there is
  exactly one way things are, and these are checks over it. So "does this
  month's close assignment break any rule, and which rows?" is a question
  you can now type.

  Three cells, given the same arguments, say three things about one
  answer, and the search behind them runs once. `=OPTIMIZE(...)` gives the
  rows — or, when a rule is broken, its **header row with nothing under
  it**, because rows that break a rule are not an answer and handing them
  back would look like one. `=OPTIMIZE_STATUS(...)` says "no schedule
  satisfies every rule", then names which checks are broken and by how
  many rows. And the new `=OPTIMIZE_VIOLATIONS(...)` spills the evidence
  as a table you can filter, count and ask further questions about:
  `Check`, `Rule` and `Where` — the rule exactly as you wrote it, and the
  rows that broke it, named. Those three columns are the same for every
  program, so a formula written over one of these tables keeps working
  over the next. With nothing broken it spills its header row and nothing
  under it, in the same shape, so nothing reading it breaks either.

  **A requirement over your data is checked, never quietly granted.**
  `(require (approved t2))` when `t2` is not in your approvals table
  reports that it is not — it does not add a row so that it is. For a
  compliance check that distinction is the whole point.

  Everything you could already write inside a rule works inside a check:
  "nobody reviews what they prepared", "every reviewer is senior",
  "nobody on the rota is untrained" (a `not`), "nobody holds more than two
  roles this month" (a `count`), "nothing over forty hours" (a
  comparison). Both directions, too — `require` says what must hold
  wherever something else does, `forbid` says what may never all hold at
  once, and neither makes you write the other one inside out.

  A rule of the form "every night has *some* senior on it" is still
  written as a rule that finds them followed by a `require` over it, and
  if you write it as a bare requirement the message says so and shows you
  the two lines. Nothing else about how a program is written changed, and
  every `DATALOG` question answers exactly what it did.

  Tested with ninety-two new automated checks, and then by hand in a live
  workbook: fourteen numbered steps, each on its own fresh sheet. Among
  them is the segregation-of-duties case this engine was scoped around,
  answered end to end: three close tasks, four staff, and the one row
  where the same person prepares and reviews and is not senior either —
  both broken rules named, on that row, with the workload cap correctly
  *not* firing. Also checked by hand: the evidence table named through
  Name Manager and then read back by a `DATALOG` question by its own
  column name; a check written with your Table's column names rather
  than positions; and the three other engines answering exactly as
  before.

- **Fixed: a rule that mentions no names at all no longer breaks the
  question.** A rule whose body is entirely fixed values — "carbon wheels
  need the carbon frame", naming two catalogue items and nothing else —
  used to stop the calculation with a Visual Basic error instead of
  answering. It affected `DATALOG`, `SQL`, `PROLOG` and `OPTIMIZE`
  equally, and it had been there since the first version of the
  question engine; nothing had written such a rule until a *check* needed
  to, because a rule that names nothing derives only one fixed fact and
  looks pointless until you are ruling something out. Both shapes of it
  are now permanent test cases.

- **When a question names something that does not exist, the message now
  tells you what does.** If a rule or a question names a relation nothing
  defines — almost always a misspelling, or a table whose name is not what
  you think — `DATALOG`, `SQL`, `PROLOG` and `OPTIMIZE` all told you to
  "check that the table argument's name matches" without saying what the
  names actually were. They now end with, for example:

  > The names this program does define, table arguments first, are:
  > parent, kid.

  Table arguments come first deliberately, because a table whose name is
  not what you expect is the usual cause. The commonest way to get there:
  select a range, press Ctrl+T, and then type the name into the **Name
  Box** above column A instead of the **Table Name** box on the Table
  Design tab. The first makes an ordinary defined name and leaves the table
  called `Table1`; only the second renames the table, and it is the
  table's own name that a rule must use. That looks identical from the
  formula bar, and it cost the author of this release two test steps before
  the message was improved to say so.

- **Non-English text in a table can no longer be confused with other
  text.** Behind the scenes, `OPTIMIZE` remembers an answer so that asking
  again costs nothing — and it recognises a repeat question by a
  fingerprint of your rules and of every cell of every table you passed.
  Making that fingerprint exact meant fixing something real: the only text
  fingerprint Frazaro had went through Windows' legacy code page, where
  `Zoë` and `Zoe?` could come out identical. They no longer can, for any
  text Excel can hold. Numbers are fingerprinted by their exact value and
  never by how they are displayed, so no locale or rounding gets in, and
  `1` and `"1"`, a blank cell and an empty one, are all told apart.
  Nothing you can see changes; what it buys is that a remembered answer is
  never the wrong answer. The memory is also allowed to vanish at any
  moment — editing the macro project empties it — and losing it costs a
  moment's recalculation and never changes a result.

- **The test questions for the coming `OPTIMIZE` function, answered before
  it exists.** Twenty small, real questions the optimizer will have to
  answer, from five kinds of work. Who prepares and who reviews each
  month-end task, so nobody checks their own work. A weekend roster where
  two people can't share a shift. A wedding seating plan with wishes of
  different weights. The best-margin bike quote under a price cap. Fitting
  exams into sittings so nobody sits two back to back. Each answer was
  worked out by hand first, then re-checked by a script that tries every
  possible arrangement, and again by clingo, an established answer-set
  solver run by hand outside Frazaro. All three agreed on every answer.
  Seven of the twenty have no valid answer, and four
  of those fail on simple arithmetic, such as more jobs than people to do
  them; the engine will be expected to say that in one sentence, before it
  searches. Nothing you can run changes: this is the yardstick the engine
  will be measured against.

### Known open security items

**Closed this release:** nothing. None of the changes above is a security
item: one reads a spilled range that Excel already showed you, one is a set
of test questions, and the new function answers what `DATALOG` already
answered. The exact-fingerprint fix is worth naming here even so, because
it touches the same SHA-256 the phrasebook-consent record is keyed on: that
record was never affected — it has always been fingerprinted from raw
bytes, not through the code page — and the fix adds a new way to
fingerprint text without changing the existing one. Nothing in any of this
makes a network call. Standing advice unchanged. The full list of open
items is in `docs/BETA_REARVIEW.md`, in plain words in `README.md`.

## 0.6.1

### What changed

- **Safety fix: Uninstall Frazaro could delete the wrong workbook.** In
  0.6.0, with another workbook open that carries Frazaro's own code (a
  developer's working copy, or anyone who imported the modules into their
  own file), pressing **Uninstall Frazaro** could run that workbook's copy
  of the command. It then removed *that* workbook from disk, permanently,
  bypassing the Recycle Bin. It happened to the project's own development
  workbook. Uninstall now refuses to touch anything but a Frazaro add-in
  file (`.xlam`). It checks twice, once when you press the button and again
  just before the file is removed, and the removal step refuses any other
  kind of file. The same dialog also told you to delete, by hand, any
  folder named `scripts` next to the add-in, whether or not it was
  Frazaro's. It now lists Frazaro's own files (`prelude.vla`, `english.vla`,
  `espanol.vla`) by name, and only when that folder holds nothing else.
  Tested live both ways: pressed with the development workbook active, it
  refuses and names that workbook; pressed from a blank workbook, it removes
  the add-in and leaves its `scripts` files where they were. If you use
  Uninstall Frazaro, update first.

  *Still open:* the cause is that Frazaro's ribbon buttons name their
  command without naming the add-in, so while another workbook with
  Frazaro's code is active, every button runs that workbook's copy. Only
  Uninstall can delete a file, and it is now guarded. The rest is `U.24` on
  the roadmap. If you keep Frazaro's modules in a workbook of your own,
  click into a different workbook before pressing a Frazaro button.

- **Questions about your rules answer five to ten times faster, with the
  same answers.** 0.6.0 measured how large a Table a question can read, and
  most of the time went on one small check repeated about thirteen times a
  row. It now costs almost nothing. On the same machine as before: a
  thousand rows answer in under half a second (they took over two), and ten
  thousand in about four seconds (they took twenty-five). A rule written
  with "otherwise" gained most and now costs about three and a half times
  an ordinary one, not five. "Directly or not" is faster too, but gained
  least, because most of its cost is working out every pair in the chain
  before narrowing to the person you asked about: a thousand people in a
  wide organization now take about three seconds, and a hundred in one
  reporting line about four, down from twenty. A hundred thousand rows are
  still out of reach. The generated code in your own workbook uses the
  same check, so it gets the saving the next time you compile.

- **A new release check: `tools/check_vladict_guard.ps1`.** The speed-up
  above is invisible to every test: putting the slow check back gives
  exactly the same answers, so every suite would stay green while every
  question got six times slower again. This check reads the text of the
  seven places the fast check now lives and fails the release if any of
  them asks the slow question again. It also refuses one shape by name: a
  test for "is this empty" joined on one line to "is this a list". VBA
  answers the second part even when the first has already said empty, and
  then raises an error. That shape shipped in this item's first build and
  was caught in the live test.
  Tested both ways: it fails that first build in all five places, fails a
  copy with the helper squeezed back onto one line, and fails the code as
  it was before the change.

- **The fourth engine has its name before a line of it exists: `OPTIMIZE`,
  not `SOLVE`.** It is the one that will produce a decision — who works
  which shift, who sits where — from choices, constraints and an objective
  over the same rules the other three read. Nothing of it is built, and the
  README says so. The name was settled now because it goes into your
  formulas the day the first piece ships, and a name that reads as a task
  is one a non-programmer can guess the meaning of, where `SOLVE` named no
  task at all. `OPTIMISE` will work too.

- **Eight sample procedures to start from, in a new `examples/` folder.**
  They are the kind of standard operating procedures people already keep in
  Word, written so Frazaro can run them, easiest first:
  01 Tidy the Sales Export (five sentences), 02 Weekly Sales Summary, 03
  Expense Report Audit, 04 Accounts Receivable Aging, 05 Sales Pivot by
  Region, 06 Month-End Close, 07 Inventory Reorder and 08 Shift Coverage.
  That spans sales, finance, accounting and operations, as `.txt` and
  `.docx` files. All of them run on one workbook, `Frazaro Sample
  Data.xlsx`, which opens on a Start Here sheet, so there is nothing to set
  up. Open it, press **Load Instructions**, pick
  `01 Tidy the Sales Export.txt`, then **Validate Instructions** and
  **Interpret and Run**. `examples/README.md` walks through the rest.

- **A practice procedure, written the way real ones are.** `Practice -
  Expense Reimbursement (as written).docx` has a title, a "Performed by"
  line and steps like "Send the total to payroll", all lines Frazaro cannot
  run. Validate it, then either put `#` in front of each flagged line, which
  keeps it as a note, or rewrite it as an instruction. That is the whole
  process for bringing your own SOP.

- **For painters: `examples/joy.txt`.** Bob Ross's fifteen paints and four
  bases, as colours you can name in any program. Load it and run it for a
  swatch sheet, or copy its `Define` lines to the top of your own procedure
  and write `Set fill-color of range A1:D1 to phthalo-blue.`

- **The README's first example is now a real procedure** (receivables
  aging, from sample 04) instead of a test program, with a pointer to
  `examples/` for anyone new.

- **For contributors: `tools/build_examples.ps1`.** Git cannot show a change
  inside a `.docx` or `.xlsx`, so every sample's text and every row of sample
  data live in this script, and the files are built from it. A rebuild with
  nothing changed is byte-for-byte identical. It needs no Word or Excel, and
  skips any file that is open instead of failing.

- **`OPTIMIZE` measured before it is built (`OPTIMIZE.0`).** Nothing you can
  run has changed. What changed is what the project knows about the engine
  that will build schedules. Its costs were measured on real-sized
  rosters, up to 50 people over four weeks, using the engines that exist.
  Three things came out of it that shape what you will get:
  - **A rule written as a count is thousands of times cheaper** than the same
    rule written as a list of forbidden combinations. "At most 5 shifts a
    week" took about 17 seconds as combinations for one person's week, and
    thousandths of a second as a count. So the sentences that will write
    these rules will only ever write the count.
  - **A long calculation inside a formula cannot be stopped cleanly.** Inside
    a worksheet formula, Excel silently ignores the setting that would let
    Esc stop it politely. It ignores status-bar messages and scheduled
    macros too. So long searches will be a command you run, one that can
    stop when you press Esc and keep the best schedule found so far. A
    formula will only search when the problem is small enough to answer in
    about two seconds.
  - **"No schedule is possible" is often plain arithmetic.** For example, the
    shifts need 63 people a week, and 10 people can work at most 5 each. So
    that is checked first, and said in those words, before any search.
  The full account, including the predictions that turned out wrong, is in
  `docs/OPTIMIZATION.md`.

- **Worth knowing today: Esc during a long Frazaro formula.** The probe above
  found that pressing Esc while a formula's code is running brings up
  Visual Basic's "Code execution has been interrupted" box. We expect the
  same from a long `DATALOG` or `PROLOG` question, though that is not yet
  tested in the installed add-in. If you see it, click **End**. The cell will
  show `#VALUE!` until you change one of the formula's inputs or press
  Ctrl+Alt+F9.

- **For contributors: the `OPTIMIZE.0` tools, all in `tools/`.** None of them
  ships, and none is called by Frazaro.
  - `VLA_DiagO0.bas`: the size ladder and the reference roster's Tables.
    Every answer is checked row by row.
  - `optimize0_expected.ps1`: re-derives every expected count by
    enumeration.
  - `VLA_ProbeO0.bas`: the ten host probes.
  - `optimize0_lp.ps1`: exports a roster for clingo, the answer-set solver
    used by hand as a reference. It never runs clingo and makes no network
    call.
  - `optimize0_live_steps.md`: the steps.

### Known open security items

**Closed this release:** the Uninstall Frazaro data-loss bug above, a
safety fix rather than a listed security item. Standing advice unchanged.
The full list of open items is in `docs/BETA_REARVIEW.md`, in plain words
in `README.md`.

## 0.6.0

### What changed

- **Write a policy in English, then ask questions about it.** This is the
  thing Frazaro exists for, and it starts here. You write the rule in a
  cell, in a sentence, and you ask about it in other cells. Nothing is
  hidden: the rule is text you can read and edit, and every answer
  recalculates when you change it or when the data changes.

  Put your data in Excel Tables — say `Staff` with columns Name, Cert and
  Level, `Shifts` with Shift, Needs and MinLevel, and `Leave` with Name
  and Shift. Then write the policy:

  - `Write in cell H2 that a person can-cover a shift if Shifts lists the
    shift as Shift, the cert as Needs, and the min as MinLevel, and Staff
    lists the person as Name, the cert as Cert, and the level as Level,
    and the level is at least the min, and not Leave lists the person as
    Name and the shift as Shift.`

  That is one rule, and it reads the way the policy is actually stated:
  the shift needs a certification at some level, the person holds that
  certification at some level, their level is at least what the shift
  asks, and they are not on leave for it. **The role nouns are the
  blanks** — "the person", "the shift", "the level" — and saying the same
  noun twice is how you say they must match. The "the" is optional:
  `Staff lists person as Name` means exactly the same thing.

  Then ask, in any cell:

  - `Show in cell E2 who can-cover "Night" by applying the rules in H2:H4
    to the data tables Staff, Shifts, and Leave.`
  - `Show in cell E3 what "Bob" can-cover by applying the rules in H2:H4
    to the data tables Staff, Shifts, and Leave.`
  - `Show in cell E4 whether "Bob" can-cover "Night" by applying the rules
    in H2:H4 to the data tables Staff, Shifts, and Leave.`

  "Who" and "what" spill a list under a header named for the question,
  with each answer listed once, however many ways the rule reaches it;
  "whether" answers TRUE or FALSE.

- **Ask for pairs, or name what you are asking for.** `Show in cell E5 who
  can-cover what by applying …` lists every person and shift together,
  under the headers Who and What. Say `which` and a noun to name a column
  yourself: `Show in cell E6 which person can-cover which shift by applying
  …` spills under Person and Shift. The headers always come from your
  question, never from how the rules happen to be written. A question that
  asks for the same noun twice, or a `whether` that also asks `who`, is
  refused with a note on what to write instead.

- **Facts, for the things that do not deserve a Table.** `Write in cell H7
  that "B3" is flagged.` puts one fact in a cell, and so does `Write in cell
  H8 that "Bob" manages "Carol".` Any rule in the range you ask over can use
  it — a bill an auditor flagged by hand, say, beside the rule that makes a
  big, unapproved bill a violation.

- **Rules about one thing.** `Write in cell H2 that a bill is big if Bills
  lists the bill as Bill and the amount as Amount, and the amount is greater
  than 10000.` Then ask `who is …`, `what is a violation`, `which bill is a
  violation`, or `whether "B4" is a violation`.

- **"Or" is a second rule with the same conclusion.** Write `a bill is a
  violation if the bill is flagged` in another cell, and a violation is now
  either kind. Ask over a range that holds every one of those cells: if a
  question's range holds one and leaves another out, Frazaro stops before
  anything runs and names the cell it left out, instead of quietly
  answering from part of the rule.

- **Quote the names you are asking about.** `"Night"` and `"Bob"` are in
  quotes on purpose. An unquoted word is lowercased on its way in, and
  your Table keeps its own capitals, so `night` would quietly match
  nothing. Quotes are how you say "this exact text". Numbers are the
  opposite: write `3`, not `"3"`. A number cell holds a number, and a quoted
  `"3"` would match it in one kind of question and not in the other, so it
  is refused.

- **Name your Tables as Excel names them.** List them after "to the data
  tables", separated by commas, with a comma before the "and". A name
  that could not stand in a formula as it is — one with a space, a comma
  or a quote in it — is refused before anything is written, rather than
  producing a formula that quietly means something else.

- **Conditions you can write today.** A Table row (`Staff lists the
  person as Name, …`), a relation between two roles (`the person holds
  the cert`), a set (`the bill is big`), a comparison (`is at least`, `is
  at most`, `is greater than`, `is less than`), and `not` in front of any
  of them. Join them with `, and`. A rule can use another rule's
  relation, so a longer policy can be written as several sentences in
  neighbouring cells and asked about as one — name the whole range, like
  `H2:H4`. A fixed value stands wherever a noun can: `Roster lists the
  person as Name and "Ops" as Dept`, `the person reports-to "Alice"`, `the
  amount is greater than 10000`. There is no `the dept is "Ops"`: write the
  value where the dept is read, and Frazaro tells you so if you forget.

- **It tells you when a blank is never filled in.** If you write `the
  level is at least the min` but nothing in the rule ever says where the
  level comes from, Frazaro stops and says so, naming the noun you used,
  instead of answering from a blank. This grammar's own words — `is`,
  `lists` and the rest — are refused as relation names for the same
  reason, and so is any name starting `vla-`: Frazaro writes a few helper
  rules of its own under that prefix, and a name of yours must never be
  mistaken for one of them. The same goes for what a rule concludes: `a
  person can-cover a shift if Staff lists the person as Name` never says
  which shift, so it would be true of every shift there is — it is refused,
  naming the shift.

- **A misspelled relation is named, in every kind of question.** `Show in
  cell E2 who can-drive "Night" …`, when your rules only ever say
  `can-cover`, used to show the header with nothing under it — which looks
  exactly like "nobody". It now says `'can-drive' is used in a rule, but
  nothing defines it`, the way a "whether" question already did. The same
  check covers every `=DATALOG(...)` formula: a rule that reads a relation
  no fact, no rule and no Table defines is refused by name before anything
  is worked out — including under `not`, `count` and `sum`, where the old
  silence was worse than empty: a misspelled `not` let everyone through,
  and a misspelled `count` answered 0. **Every rule in the text is
  checked, not only the ones your question uses**, so pass every Table the
  rules name, or keep rules that read different Tables in different ranges.
  A Table with no rows is fine: it is still a Table you passed.

- **`=DATALOG(...)` answers a yes-or-no question with TRUE or FALSE.** Write
  the fact you are asking about as the query, every value filled in:
  `=DATALOG("(rule (route X Y) (links X Y)) (rule (route X Y) (links X Z)
  (route Z Y)) (query (route ""A"" ""D""))", Links)` shows TRUE if A can
  reach D and FALSE if it cannot. It is a real TRUE or FALSE, so `=IF(...)`
  and conditional formatting read it. It finishes even when the data loops
  back on itself — A to B to C and back to A — where `=PROLOG(...)` stops
  with a refusal. The fact is checked exactly the way a rule checks it, so a
  number is written bare (`3`) and text must match the Table's capitals. To
  list answers instead, query a relation by name, as before. Three shapes
  are refused, each with a note on what to write instead: a query with a
  blank still to fill in, like `(query (route "A" Where))`; one that names
  Table columns, like `(query (links (from "A") (to "D")))`; and
  `(headless)` beside a TRUE-or-FALSE question.

- **`=DATALOG(...)` can also ask "is there nothing that…?"** Put `not`
  around the fact you are asking about, and leave a blank for anything
  that may be any value: `=DATALOG("… (query (not (route ""A"" X)))",
  Links)` is TRUE when A reaches nowhere and FALSE when it reaches
  somewhere. A blank written twice must be the same value, so `(query (not
  (link X X)))` asks whether nothing links to itself. This is how "does
  every shift have someone to cover it?" is asked: write a rule for a shift
  nobody covers, then ask whether there is no such shift. It is a real TRUE
  or FALSE, and it finishes over data that loops. A blank outside `not`,
  like `(query (route "A" X))`, is still refused with a note on how to list
  the answers instead, and a `not` with nothing, or with a bare name, under
  it now says what is wrong rather than naming something you did not write.

- **Say "directly or not" to follow a relation any number of steps.**
  `Write in cell H3 that a person is-under a boss if the person reports-to
  the boss directly or not.` means the person reports to the boss, or to
  someone who does, and so on up the chain. You can say it in a question
  too: `Show in cell E2 who reports-to "Alice" directly or not by applying
  the rules in H2:H2 to the data tables Reports.` lists everyone under
  Alice, while the same question without the words lists only the people
  who report to her directly. It finishes even where the data loops back on
  itself, like routes from A to B to C and back to A, and it follows a chain
  of any length. Frazaro writes the two rules that do this into the rule's
  cell for you, named after the relation (`vla-any-reports--to`).

- **Every "whether" question is now answered by DATALOG.** The answers are
  the same TRUE or FALSE, and a question over data that loops now finishes.
  One thing behaves differently: DATALOG checks every rule in the range, so
  if one rule names a relation nothing defines, a "whether" question is
  refused by name even when it never uses that rule — where it used to
  answer. Fix the spelling, or keep rules that do not belong together in
  different ranges.

- **Two kinds of rule are refused before anything runs.** A rule that asks
  its own relation first — `a person is-under a boss if the person is-under
  the middle, and the middle reports-to the boss` — would never finish, so
  it is refused with the fix: put that condition last. And a relation named
  after the Table it reads, like `a source feeds a target if Feeds lists …`,
  is that Table, so the rule only reads itself: it is refused, whether the
  two names meet in one sentence or in two cells. Give the relation a name
  of its own. "directly or not" after a set, a comparison or a Table row,
  or in what a rule concludes, is refused too, with a note on where it
  belongs.

- **Ask how many.** `Show in cell E2 how many people can-cover "Night" by
  applying the rules in H2:H4 to the data tables Staff, Shifts, and Leave.`
  puts one number in the cell, and counts each person once, however many
  ways the rules reach them. Put the value first to count the other side:
  `how many shifts "Bob" can-cover`. Add `directly or not` to count along a
  chain. When nobody matches, the cell shows 0.

- **Count for each member of a set, the empty ones included.** Write the set
  once, like `Write in cell H3 that a shift is listed if Shifts lists the
  shift as Shift.`, then `Show in cell E2 how many people can-cover each shift
  that is listed by applying …` spills Shift and People side by side, with a
  0 for a shift nobody can cover rather than leaving that shift out.

- **Ask what is missing, and whether anything is.** With a set for what counts
  and a set for what is covered, `Show in cell E2 which shift that is listed
  is not covered by applying …` lists the shifts nobody covers, and `Show in
  cell E3 whether every shift that is listed is covered by applying …`
  answers TRUE or FALSE — TRUE when there are no shifts at all. The set goes
  after `that is`, and a plural reads the same: `which shifts that are listed
  are not covered`.

- **Ask who alone.** `Show in cell E2 who alone can-cover "Night" by applying
  …` lists the one person who can, and nobody when two can or none can.
  `whether "Bob" alone can-cover "Night"` answers TRUE or FALSE. Because of
  this, `alone` can no longer name a relation or a set. "Name one person
  who can…" is not offered: which one it named would change with the order
  of your rows.

- **Test text in a rule.** `Write in cell H2 that a code is revenue if
  Accounts lists the code as Code, and the code starts with "GL-4".` keeps
  the codes that begin GL-4. `ends with` and `contains` work the same way,
  and `not` in front keeps the rest. Capitals must match exactly, and a
  number cell is read as its digits, so 4010 starts with "40". The code has
  to be found first, by a Table row or a relation: a text test only checks
  it. The other side may be a noun as well, like `the code starts with the
  prefix`. Because of this, `contains` can no longer name a relation — call
  it `has-part`, or another name.

- **Choose the first tier that fits, with "otherwise".** `Write in cell H2
  that a customer has-tier "Gold" if Customers lists the customer as
  Customer and the spend as Spend, and the spend is at least 10000,
  otherwise "Silver" if …, otherwise "Bronze" if Customers lists the
  customer as Customer.` gives each customer one tier, the first that fits,
  even when a customer has several rows. Each value after "otherwise" needs
  its own "if", and a value may be a noun its conditions find as well as a
  fixed one. Keep the whole choice in that one cell: writing `has-tier`
  again in another cell is refused, since its answers would stand beside
  the chosen one.

- **Put a list in one cell.** `Show in cell E2 who can-cover "Day" as one
  list by applying …` puts `Ann, Bob, Ed` in one cell, each name once, in
  the order the rows were found. `Show in cell E3 which people can-cover
  each shift that is listed as one list by applying …` spills each shift
  beside its list, with an empty cell for a shift nobody can cover. "As one
  list" follows a question that asks for one thing, or an "each"; after
  "whether", "how many", "alone" and the other shapes it is refused by name.

- **`=DATALOG(...)` and `=PROLOG(...)` can test text.** In a rule,
  `(text-starts-with Code "GL-4")` keeps the codes that start with GL-4, and
  `(text-ends-with Code "10")` and `(text-contains Name "an")` do what they
  say. Each keeps a row once, however often the text occurs, capitals must
  match exactly, and a number cell is read as its digits, so a code of 4010
  starts with 40. Put `not` round one to keep the rows it rejects. Both
  engines read the same rule the same way, so one rules range can feed
  either. These three names can no longer name a relation, a fact or a
  Table.

- **`=DATALOG(...)` can put a list in one cell.** `(textjoin People ", "
  (can-cover Person Shift))` in a rule joins everyone who can cover each
  shift into one cell — `Ann, Bob, Ed` — in the order the rows were found,
  each name once, and an empty cell for a shift nobody covers. The
  separator is whatever you write between the quotes. A list longer than a
  cell can hold is refused by name.

- **DATALOG says when you have written PROLOG.** `sub-atom`, `if`,
  `findall`, `=<`, a cut and the rest of PROLOG's own words used to be
  refused as a misspelling, as "nesting" or as "mixed keying". Now DATALOG
  names the word as PROLOG's and points at its own way of saying it — for
  `sub-atom`, the text tests above. A relation you named yourself, say
  `member`, is untouched.

- **Known limits, said plainly.** A relation's name is one word, so it is
  `can-cover`, with the hyphen, not `can cover`. Relations you declare in
  words, like `is submitted by`, are planned rather than guessed at, since a
  guess about where a relation's words end would have to be honoured
  forever. Questions are asked one at a time. A quoted name must match the
  data's capitals exactly: `"night"` finds nothing where the Table says
  `Night`, and says nothing about it. The range check sees only rules
  written by the same program: rules typed straight into cells, or written
  by another program, are not checked, and nor is a range on another sheet.
  A number kept as text in a column cannot be matched, since quoted numbers
  are refused. Adding up quantities along a chain ("how many spokes go into
  one bike") and putting things in order ("which course to take first")
  cannot be said yet. A list separates its values with a comma and a space,
  so a value that holds one reads as two. How large a Table a question can
  read has now been measured, on one machine: a few hundred rows answer in
  well under a second, a thousand rows take two to three seconds, and ten
  thousand take half a minute, during which Excel stops responding. A rule
  written with "otherwise" costs about five times an ordinary one, because it
  becomes five rules. "Directly or not" costs more again, because it works
  out every pair in the whole chain before narrowing to the person you asked
  about: a hundred people in one reporting line takes twenty seconds. Asking
  the same question again after changing one cell costs what it cost the
  first time, since nothing is remembered between answers — though changing a
  cell the question does not read costs nothing at all.

- **Lint VLA can no longer break a file it rewrites.** It used to save
  through the system's legacy code page, so a `£` in a comment came back as
  a byte that is not valid UTF-8. It now saves UTF-8, keeps a file's own
  byte-order mark and line breaks, and relinting a clean file changes
  nothing. It will not touch a generated file like `english_expanded.vla`,
  a file that is not UTF-8, or one whose reformatting would change more
  than spaces and line breaks (a `;` comment inside a form, which it would
  drop) — each is refused by name, with the line. Linting a folder shows
  what it will rewrite, and what it refused and why, before it changes
  anything. Export Expanded Phrasebook and Phrasebook Test Coverage save
  UTF-8 too.

- **Check Instructions clears every old mark.** If you deleted the text of
  a program's last sentence, or the whole program, its old OK or error mark
  stayed beside the empty row after the next Check. Now every mark from the
  previous Check is cleared first. And a program you have emptied gets the
  "Nothing to check" message instead of a "Subscript out of range" error in
  C1; Run, Interpret, Export and Show VBA each say there is nothing to do,
  too.

- **A new program tab starts in B1**, the first sentence cell, ready to type
  into, instead of in the hidden column A.

- **An empty rules text is named, not a raw error.** `=DATALOG("")` or
  `=PROLOG("")`, a formula reading a blank cell, or rules that hold only
  comments used to show "Subscript out of range". Each engine now says the
  text is empty and that a program needs at least a query.

- **A program with no sentences no longer fails.** A program of only
  comments, or a file with nothing in it, used to stop with "Subscript out
  of range" when checked, run or translated. It now translates to an empty
  program.

- **Translate to VLA marks its output, and keeps every character.** The
  `.vla` it writes now starts with a `; GENERATED` line naming the program
  it came from, so Lint VLA leaves it alone, and it is saved as UTF-8, so a
  sentence like `Put "café" into cell A1.` keeps its `é`.

- **Undo Last Run puts back the right sheet, and a Run it cannot undo no
  longer starts.** Before a Run changes anything, Frazaro saves a hidden
  copy of each sheet it can change, so Undo Last Run can put it back. When
  a program used a sheet by name (`Work on sheet Data.`, say), that copy
  was left visible as a tab like `Data (2)`, and Undo would have put the
  sheet back with the wrong contents, often blank. No error was shown.
  That is fixed. Separately, if saving a copy failed, the Run went ahead
  anyway, without Undo and without telling you. Now it stops before its
  first sentence, says which sheet could not be saved and why, and
  removes anything it had made for Undo. And a sentence that merely
  mentions a name no sheet can have, like `"see 'Q1/Q2'!A1"`, no longer
  leaves a stray `Sheet` tab each time it runs.

- **Undo Last Run holds up in three more cases.**
  - A Run that is refused because Frazaro could not save its copies no
    longer costs you the Undo you had: Undo Last Run still puts back the
    Run before it. Before, that Undo was already gone.
  - Changing only the capitals in a program's tab name (`Frazaro (sales)`
    to `Frazaro (Sales)`) no longer makes every later Run refuse, and Undo
    still finds that program's copies. Add Program now also refuses a name
    that differs from an existing program's only in capitals or
    punctuation (`q1a` beside `Q1-A`), as it already refused two names that
    shorten to the same thing.
  - With a chart sheet among the tabs, Undo could put back the wrong sheet
    or leave one renamed `VLAu_old`. It now puts back the right sheet, and
    if it cannot, it leaves that sheet as the Run left it.

- **A new release check: `tools/check_ptrsafe_declares.ps1`.** Frazaro calls
  into Windows in exactly one place — the four window calls behind the CLI's
  resizable frame — and a declaration like that is the one kind of VBA whose
  correctness depends on which Office compiles it. Written for 32-bit
  Office, it stops 64-bit Office from compiling the module at all, and
  64-bit is most installations today; written for 64-bit Office, it is
  refused by Office 2007 and older; and a window handle typed as a 32-bit
  number compiles on both, then quietly loses half its value on 64-bit. No
  compile and no test catches all three, because any one machine compiles
  only the branch written for it. This check reads the text instead: for
  nine Office versions it works out which of them compiles each
  declaration, and fails the release if any of them would refuse it or read
  it wrongly. It also holds that nothing Frazaro generates — no phrasebook
  template, no compiled module — writes such a declaration itself.
  Mutation-tested in both directions: twenty planted faults, each caught by
  the rule it was planted against, and three correct declarations that stay
  clean.

### Known open security items

**Closed this release:** none — 0.6.0 is a feature release. Four changes
touch the security surface without closing an item, listed so none is a
surprise:

- Sentences can now write `=DATALOG(...)` and `=PROLOG(...)` formulas into
  cells, and those formulas recalculate with the workbook. Both engines
  read only two things: the rules text in the cells a question names, and
  the Tables it names — no files, no network, nothing outside the
  workbook. The rules are ordinary cell text, so anyone who can edit those
  cells can change every answer that reads them; protect the sheet if that
  matters, as you would the inputs to any formula.
- The Table names a question lists are written into its formula, so each
  one is first held to Excel's own rule for a Table name. A quoted name
  carrying a comma, a quote or a bracket is refused by name, instead of
  becoming extra arguments in a formula you did not write.
- A quoted name inside a question is written into its formula with every
  quote mark doubled, so a quote inside the name stays part of the name
  rather than ending the formula's text early.
- Writing a formula is not new, and `SEC.15` below still applies:
  formulas a program writes are not screened for functions that reach the
  network. The formulas these sentences write contain only `DATALOG`,
  `PROLOG` and `TEXTJOIN`.

**Still open:** `SEC.3`, `SEC.7`, and two from the 2026-09-08 code
review — `SEC.10` and `SEC.15`. In plain words:
the remembered raw-VBA consent record still lives inside the workbook
(`SEC.10`);
formulas a program writes are not screened for functions that reach the
network (`SEC.15`); and effects like sending mail still run without a
permission prompt (`SEC.7`). `SEC.8` narrows that last one — it gates on
where the *workbook* came from — but does not close it: a phrasebook loaded
into a workbook of your own still reaches those verbs unprompted.

**Assessed and accepted, not fixed:** `SEC.12`, `SEC.14`, `SEC.16` and
`SEC.17`. Each needs a precondition an ordinary install does not meet —
mostly an Excel setting that ships off and that Frazaro never asks you to
turn on. The reasoning for each, and what would reopen it, is written down
rather than left implied.

The authoritative lists, kept current in one place instead of copied into
every release: [`README.md`](../README.md) in plain words, and
[`docs/BETA_REARVIEW.md`](BETA_REARVIEW.md) with the file, line, fix and
disposition for each.

Until these close: **load phrasebooks only from people you would accept a
macro-enabled workbook from — and treat a workbook someone sent you the
same way before you press Interpret.** Frazaro makes no network call and
does not update itself; check the README's *Known open security items*
when you return for a newer build. Vulnerability reports:
`docs/SECURITY.md`. Everything else: `docs/SUPPORT.md`.

## 0.5.6

### What changed

- **Sorting, saying whether there is a header row.** Name the column by
  its letter, and say whether the range starts with a header row that
  should stay put:

  - `Sort range A1:C50 by column B with a header row.` — row 1 stays on
    top, the rest is sorted. `Sort range A2:C50 by column B without a
    header row.` sorts every row you named.
  - `descending` (or `ascending`) goes after the column: `Sort range A1:C50
    by column B descending with a header row.`
  - **Two columns:** `Sort range A1:C50 by column B then by column D with a
    header row.` — and to set their directions, name both: `… by column B
    descending then by column D ascending …`.
  - **The whole sheet:** `Sort this sheet by column B with a header row.`

  A sort that doesn't say "with" or "without" stops before it runs and asks.

- **Filtering.** Turn the filter buttons on, show only the rows you want,
  and put everything back:

  - `Add filters to range A1:D50.` puts the filter buttons on the header
    row. Saying it again leaves them on.
  - `Filter range A1:D50 to show rows where column C is "West".` — or
    `contains "we"`, or `is greater than 100`, or `is less than 100`.
    Rows that don't match are hidden, not deleted. A second condition on
    another column narrows the first: West rows *and* over 100.
  - `is 100` matches the number, however the cell shows it — `$100.00`
    included — and `"West"` matches West exactly, not Western. A `*` or
    `?` in what you type is just a character.
  - `Clear the filter conditions.` shows every row again and keeps the
    buttons. `Remove the filters.` takes the buttons away too.
  - `Copy only the visible cells of range A1:D50 to F1.` copies what a
    filter leaves showing — rows and columns that are hidden stay behind.

  Filters work one set per sheet, the way Excel's do: adding them to a
  second range while the first still has them stops and says so, and so
  does filtering an empty range. A filter sentence that stops leaves the
  sheet exactly as it was. In a sort or a filter, a column that isn't part
  of the range — `by column F` on `A1:C50` — stops and names the column.

- **Three sentences you may already use now have clearer twins.** They
  keep working exactly as before. `Sort range A1:C50 by column B1.` always
  keeps row 1 where it is, even when row 1 is data — the new sentences say
  `with a header row` or `without`. `Keep only rows of range A1:D50 where
  column 3 is "West".` counts columns from the start of the range and
  hides the other rows rather than deleting them — `Filter range … to show
  rows where column C is …` names the column by its letter and says it
  shows. `Show all rows.` clears filter conditions and does not unhide rows
  hidden with `Hide row` — `Clear the filter conditions.` says which it is.

- **Number formats, for a cell or a range.** Money, percentages, plain
  numbers, dates and times, each in one sentence:

  - **Money, with the currency named:** `Format range B2:B9 as dollars.` —
    or `euros`, or `pounds`. And Excel's accounting layout, with the sign
    at the left and negatives in brackets: `Format range B2:B9 as
    accounting in dollars.`
  - **Percentages and plain numbers:** `Format range C2:C9 as percent.`,
    `Format range D2:D9 as a number.`, and `… as a number with thousands
    separators.`
  - **Any of those with a set number of decimals:** `Format range B2:B9 as
    euros with 0 decimals.`, `Format cell C2 as percent with 1 decimal.`,
    `Format range D2:D9 as a number with 0 decimals and thousands
    separators.` (0 to 30 decimals.)
  - **Dates and times:** `Format range A2:A9 as a short date.` — or `a long
    date`, or `an ISO date` (2025-12-09) — and `Format range E2:E9 as a
    time.`
  - **Back to plain, or anything else:** `Format range A1:A9 as general.`
    clears the format; `Format range A1:A9 using "00000".` takes any Excel
    format code, written the way Excel's own Format Cells box writes it.
  - **Text, for what you type next:** `Format range A2:A9 as text for new
    entries.` Anything typed there afterwards stays exactly as typed —
    `007` keeps its zeros. A number already in the cell stays a number,
    which is what Excel's own Text format does, and the sentence says so.

- **Formats follow the person reading, and the currency follows the
  numbers.** The same workbook opened on computers set up for different
  countries shows dates in each country's own order and uses each
  country's own decimal point and thousands separator — so `as a short
  date` is 09/12/2025 on a UK machine and 12/9/2025 on a US one, both
  correct. The currency never changes that way: dollars stay dollars
  wherever the file is opened, because the currency is a fact about the
  numbers, not the computer. That is why the sentence names it.

  The older `Format cell A1 as currency.` and `… as date.` still work
  exactly as before, and it is worth knowing what "before" was: `as
  currency` has always shown *the currency of the computer opening the
  file* — a $ in the US, a £ in the UK, on the same figures. If your
  numbers are in one currency, say which: `as dollars`. `as date` keeps
  month, day, year in that order everywhere; `as a short date` follows
  the reader.

- **Formatting sentences now reach a whole range, not just one cell.**
  Five sentences only ever took a single cell — `Make cell A1 bold.` would
  refuse `A1:C3`. Each now has a range version, worded the same way with
  `range` in place of `cell`:

  - `Make range A1:C1 bold.` (and `italic`)
  - `Make range A1:C1 blue.` — any of the eight named colours
  - `Set font-color of range A1:C1 to "#FF0000".`
  - `Set fill-color of range A1:C1 to hot-pink.`
  - `Set font size of range A1:C1 to 14.`

  The cell versions are unchanged.

- **Twelve new ways to make a sheet look right.** Each new sentence
  below takes a cell or a range — `cell A1` or `range A1:C3`:

  - **Undo bold and italic:** `Make range A1:C1 not bold.`,
    `Make cell A1 not italic.`
  - **Underline and strike through:** `Underline range A1:C1.`,
    `Strike through cell A1.` — and the one sentence that takes marks off
    again: `Remove underline from …`, `Remove strikethrough from …`,
    `Remove borders from …`.
  - **Typeface:** `Set font of range A1:C1 to "Courier New".` Put a font
    name in quotes; a name with a space in it has to be.
  - **Vertical alignment:** `Align range A1:C1 to the top.` — or `middle`,
    or `bottom`. (Left, right and centre were already there.)
  - **Indent and rotate:** `Indent range A1:C1 by 2.` (0 to 15 levels),
    `Rotate text in range A1:C1 by 45 degrees.` (−90 to 90).
  - **Borders, three ways, each saying which lines it draws:**
    `Add a border around range B2:D4.` draws the outside box only;
    `Add a bottom border to range B5:D5.` draws one edge (`top`,
    `bottom`, `left` or `right`); `Add borders to every cell in range
    A1:C3.` draws every line, inside and out.
  - **Clear a fill:** `Clear fill-color of range A1:C1.`

- **Border colour, as part of drawing the border.** Say `colored` and a
  colour right after the word border: `Add a border colored red around
  range B2:D4.`, `Add a bottom border colored green to range B5:D5.`, `Add
  borders colored "#0000FF" to every cell in range A1:C3.` Any of the eight
  colour names works as it is — red, yellow, black, blue, cyan, green,
  magenta, white — and any other colour as a code in quotes, like
  `"#FF69B4"`; a name you have defined yourself, like `hot-pink`, goes in
  quotes here too. Each sentence colours only the lines it draws — the box
  around a range does not draw its inside lines.

- **Two sentences you may already use now have clearer twins.** `Add
  border to range A1:C3.` draws a line around *every cell*, though it reads
  like it draws one box around the range; `Clear color of cell A1.` clears
  the *fill* and leaves the text colour alone, though "color" could mean
  either. Both keep working exactly as before — nothing you have written
  changes. The new spellings say what they do: `Add borders to every cell
  in …` and `Clear fill-color of …`, and they are the ones the examples use
  from now on. This is a new standing rule for every sentence Frazaro adds:
  **where Excel has two neighbouring operations, the sentence names the one
  it performs.** (A plain "Set border-color of …" was held back under it:
  Excel's own way of doing that also draws lines you did not ask for.
  Border colour arrives instead as part of drawing the border — see above.)

- **Colour names in quotes now work wherever a colour code does.** `Set
  font-color of cell A2 to "red".` used to stop with *"'red' is not a
  color"*; it now means red, like any of the eight names. Nothing that
  worked before changes.

- **Six colours now work under Interpret.** `Make cell C4 black.` — and
  `blue`, `cyan`, `green`, `magenta` and `white` — has always translated
  and run with Run, but stopped with *"there is nothing stored at key
  'vbblack'"* under Interpret; only `red` and `yellow` worked there. All
  eight now work both ways.

- **Interpret can set five more formatting properties, each reviewed by
  name.** Interpret only touches the parts of Excel someone has read and
  listed, and refuses everything else in words. This release adds five —
  underline, strikethrough, vertical alignment, indent and text rotation —
  each of which changes how a cell looks and nothing else. No new
  *action* was added: the outline border is drawn as four single-edge
  lines rather than through a new Excel command.

  Sorting and filtering add four more, also by name: taking a sheet's
  filter buttons away (it can only take them away, never add them), and
  three that only find cells already on the sheet — a column of a range,
  the part of the sheet in use, and the visible cells of a range. Sorting
  and filtering themselves were already on the list; they now also take
  a second sort column and a second filter condition.

- **PROLOG can work with text.** A spreadsheet's whole subject is cell
  values, and until now PROLOG could not take one apart or put two
  together. Seven goals do that now:

  - `(atom-length Text N)` — how many characters. `(atom-length "hello" N)`
    gives `5`.
  - `(atom-concat A B Whole)` — join two pieces: `(atom-concat "Item " 42 X)`
    gives `Item 42`. Given the whole, it takes it apart instead:
    `(atom-concat "ID-" Rest "ID-42")` gives `Rest` = `42`,
    `(atom-concat Stem ".xlsx" "report.xlsx")` gives `report`, and with
    both halves left blank it lists every way to split.
  - `(sub-atom Text Before Length After Part)` — any piece, by position or
    by content. `(sub-atom "Frazaro" 2 3 After Part)` gives `aza`;
    `(sub-atom Email Before 1 After "@")` finds where the `@` is. Positions
    count from 0, the way Prolog counts them.
  - `(atom-number Text N)` — text to a number and back.
    `(atom-number "42" N)` gives the number `42`; text that is not a number
    simply does not match, so it doubles as the test "is this a number?".
  - `(upcase-atom Text Upper)` and `(downcase-atom Text Lower)` — case.
  - `(atomic-list-concat Parts Separator Whole)` — split and join.
    `(atomic-list-concat P "," "a,b,c")` gives the list `(list "a" "b" "c")`,
    ready for `length`, `member` and the other list goals; run the other
    way it joins a list. `(atomic-list-concat (list First Last) " "
    "Ada Lovelace")` fills in both names at once.

  The names are real Prolog's, with a hyphen where Prolog writes an
  underscore, the way `sum-list` already is. Type the underscore version
  — `atom_length`, `sub_atom` — and Frazaro tells you the hyphenated one
  instead of quietly finding nothing.

- **What a text goal hands back is text.** The result behaves exactly
  like the value of a text cell: `(atom-concat 4 2 X)` makes the text
  `"42"`, not the number 42, and to compare a result with something you
  typed, quote it — `(== X "abc")`. Compare it with an unquoted name and
  Frazaro stops and explains the difference rather than quietly answering
  no. The values you *give* a text goal are read as text whichever way
  they were written, so `(atom-concat ab c abc)` is true and
  `(downcase-atom "ENG" eng)` is true.

- **Changing case gives the same answer on every computer.** The usual
  way to change case in Excel's own language depends on the Windows
  language settings — a Turkish Windows lowercases `I` differently — so a
  cell's answer would have depended on whose machine computed it.
  `upcase-atom` and `downcase-atom` instead carry their own table: A–Z and
  the accented letters of Western and Central European languages,
  Spanish's `ñ`, `á` and `ü` among them, and Polish, Czech and Turkish
  letters too. Letters from other alphabets — Greek, Cyrillic and so on —
  are refused by name rather than passed through unchanged and looking
  finished. Characters with no case at all, like digits or `€`, pass
  through as they are. Four characters whose case is genuinely disputed
  — the micro sign `µ`, the Turkish dotless `ı` and dotted `İ`, and the
  old long `ſ` — are refused in the one direction where the authorities
  disagree.

- **Emoji and counting.** Excel counts an emoji as two characters and
  Prolog counts it as one. The goals that count or cut at a position —
  `atom-length`, `sub-atom`, and `atom-concat` when it lists every split —
  refuse such text and say why, rather than silently pick one of the two
  answers. The goals that do not count, like changing case, pass emoji
  through untouched.

- **Taking a long text apart in every possible way has a limit, and says
  so.** `(sub-atom Text B L A S)` with only the text given lists every
  piece of it: 105 pieces for a 13-character text, 120 for 14, and so on
  up to 99,681 for 445 characters, which is as much as one query may try.
  Past that it is refused by name *before* it starts, with a message
  saying to fill in more of the arguments. Anything more specific — a position, a length, the piece
  you are looking for, or a known start or end for `atom-concat` — is
  answered directly and works on a text of any length.

- **Every number PROLOG writes is now written one way.** Until now a
  number could get two different spellings depending on where it came
  from. The result of `(is ...)` followed the computer's regional
  settings, so on a Windows set to write `0,5` the next calculation
  refused it as not a number. A table cell holding `0.5`, or a total from
  `sum-list`, was written `.5` without its leading zero — and so it never
  matched a `0.5` you typed: `(sum-list (list 0.25 0.25) 0.5)` answered
  *no*. Both now read `0.5` on every machine.

- **`(length "hello" N)` now points you at `atom-length`.** It is the
  first thing most people type. It is still refused — a piece of text is
  not a list — but the message now names the goal you wanted, and
  `(append "ab" "c" X)` names `atom-concat` the same way.

- **`(whole 3)` now points at `(whole? 3)`.** It used to be an unknown
  name that quietly found nothing. The near-miss spellings Frazaro
  recognises — a hyphen for an underscore, a missing question mark — are
  now worked out automatically from the full list of names on every
  release, which is how this one was found missing.

- **PROLOG refuses Prolog's side-effect goals, for good, and says why.**
  `write`, `assert`, `random` and the rest of that family used to be
  unknown names here, and until this release an unknown name quietly found nothing — so the
  line everyone types while debugging, `(query (p X) (write X))`, answered
  with an empty column and looked like "no match". Each is now refused
  with a message giving the reason and what to do instead:

  - **Changing the program while it answers** — `assert`, `asserta`,
    `assertz`, `retract`, `retractall`, `abolish`. Excel recalculates a
    formula whenever it chooses, as often as it chooses, so an answer that
    depended on how many times it had run would be wrong in a way no one
    could see. To collect answers use `(findall X Goal Bag)`; to count
    them, `(length Bag N)`.
  - **Printing** — `write`, `writeln`, `print`, `nl`, `format`, `writeq`,
    `write_canonical`, `write_term`. A formula in a cell has nowhere to
    print; what `PROLOG` returns *is* its output. Put the variable in the
    query and it fills a column, one row per answer.
  - **Remembering a value between goals** — `b_setval`, `b_getval`,
    `nb_setval`, `nb_getval`, `gensym`. In Prolog a value kept this
    way outlives the query, and a formula must not carry anything from
    one recalculation to the next — a counter would count how often
    Excel had recalculated. Pass the value along as an argument instead.
  - **The clock and the dice** — `random`, `random_between`,
    `random_member`, `random_permutation`, `get_time`, and `random`,
    `random_float` and `cputime` inside arithmetic, as in
    `(is X (random 10))`. Their answer would change every time Excel
    recalculated. Excel's own `RAND()`, `RANDBETWEEN()` and `NOW()` do
    this in the open: put one in a table you pass to `PROLOG`.
  - **Reading from outside** — `read`, `read_term`, `consult`, `halt`.
    `PROLOG` reads only its own program and the tables you give it.

  Written bare, the way Prolog writes them — `nl`, `halt` — they are
  refused the same way, and the hyphenated spellings (`random-between`,
  `get-time`, …) are refused too. A program using `format` with one
  argument in one place and two in another is told about `format`, not
  about its arities. A rule that contains one of these goals is refused
  only when it actually runs, so a rule you never call does no harm.
  None of these is waiting to be built.

- **More reserved words.** Fifty-four names join the reserved set: the
  seven text goals, their seven underscore spellings, `whole`, the
  twenty-eight goals above and eleven hyphenated spellings of them. If a
  knowledge base of yours uses one of those as a predicate name it will
  need renaming; `write`, `read`, `print`, `format` and `whole` are
  the plausible ones. `tab` and `flag` are deliberately **not** reserved:
  a sheet tab and a flagged order are ordinary things to keep facts about.
  The same list applies to the name of a table you pass to `PROLOG`, in
  any capitalisation: a Table named `Write` or `Between` is refused as
  a reserved word rather than loaded, so rename it.

- **A predicate nothing defines now stops the formula and says so.** A
  misspelled name used to find nothing, quietly:
  `=PROLOG("(fact (parent tom bob)) (query (parnet tom X))")` answered
  with an empty column and looked like "no match". Now it says
  `'parnet' is called by this query` but nothing defines it, and where a
  definition could come from — a `(fact ...)`, a `(rule ...)` or a table
  you pass in. The silence was worst where it was wrong rather than
  empty: `(not (parnet tom bob))` answered TRUE, and a `findall` over a
  misspelled goal collected nothing and counted it as zero. Both now stop.

  PROLOG checks this before it answers anything, and only for what your
  query can reach — the predicates it calls, and the ones those rules
  call. A rule nothing calls is not examined, so one cell of rules can
  serve several formulas that pass different tables. Inside what the
  query can reach, it is checked even on a branch today's data never
  takes — the else-part of an `(if ...)` that never runs — because that
  formula would otherwise break the day the data changed. A table you
  pass that has no rows is not undefined: it is there and empty, and a
  query over it returns no rows, as before.

  If a program of yours used an undefined name on purpose, as a goal
  that always fails, write one that matches nothing instead: `(= a b)`
  fails every time.

- **PROLOG answers questions about real-sized Tables.** Until now a query
  could try only 120 things in all, and every row it looked at counted, so
  a question about a Table of more than about 120 rows stopped. So did
  "who reports to Alice, directly or not" over a Table of six. The message
  also blamed your rule for going round in circles, when the rule was
  fine. There are now separate limits for separate things, and each says
  what actually happened. Nothing you have already written changes
  meaning: the programs that answered before answer the same way, and the
  only ones whose answer changes are those that used to be refused.

  - **How deep a query goes: 120 rules deep**, the same safety limit as
    before. A rule that calls itself forever still stops here, and so does
    data that loops back on itself (A reports to B, who reports to A). The
    message now also names the third cause, a chain longer than PROLOG
    follows, and says that a DATALOG question follows a chain of any
    length.
  - **How much a query tries: 100,000 facts and rules.** This is a limit on
    SEARCHING, not on the size of your data, and the two are not the same:
    reading a Table spends one try per row, so a plain question can read
    100,000 rows, while a join of two Tables spends one try per PAIR, so two
    Tables of a few hundred rows each is also about the limit. Past it, the
    message says the query is trying too much — never that your rule is
    wrong — and suggests putting a known value where the question has an
    unknown, or asking it as a DATALOG question, which joins large Tables
    without trying every pair.

- **Longer lists, up to a thousand.** `findall` gathers up to 1,000 things
  into one list, and `length`, `member`, `==` and the rest work on the
  whole of it — where before, a list could not outlast the 120-step
  ceiling. Past a thousand it stops and says so, and says what to ask
  instead: reading a Table of any size is fine, holding all of it inside
  one value is not, and a DATALOG question counts a set of any size. (The
  limit is Excel's own: a list is a chain, and letting go of a very long
  one runs the host out of stack space. A thousand is eight times under
  where that was measured to start.) An answer too long to show in one
  cell (Excel allows 32,767 characters) is refused by name, saying which
  answer and how long, rather than left for Excel to show as something
  else. `(between 1 99999 X)` now generates all 99,999 values.

- **Cut in parentheses is refused.** Cut is written on its own, between
  the goals: `(rule (first X) (p X) !)`. Written `(!)`, it used to be a
  goal nothing could run, which quietly failed — so the rule never
  answered. It now stops and says how to write it.

- **A spelling mistake is reported as a spelling mistake.** Using a
  Prolog spelling at two sizes — `(atom X)` in one place and
  `(atom X Y)` in another, or `(integer? X)` beside `(integer? X Y)`
  — used to be blamed on the arguments: "used with 1 argument(s) in one
  place and 2 in another". It now gets the message it gets when written
  once: that `(atom ...)` is written `(atom? ...)`, or that
  `integer?` is not available and what to ask instead.

- **Two short documents for whoever decides whether Frazaro is
  allowed.** [`docs/IT_REVIEW.md`](IT_REVIEW.md) gives an IT reviewer two
  pages: what Frazaro installs and writes, including what uninstalling
  leaves behind; everything it can reach; what it sends over a network
  (nothing of its own); how it updates; and how it is removed.
  [`docs/COMPARISON.md`](COMPARISON.md) sets Frazaro beside Copilot in
  Excel, Office Scripts and Python in Excel on one page, including what
  each of those does better, and every claim about them quotes
  Microsoft's own documentation. A new check,
  `tools/check_no_network.ps1`, runs on every change and before every
  release. It fails if code that could reach the network ever appears in
  the add-in, so "no network" is kept true rather than hoped for.

### Known open security items

**Closed this release:** none — 0.5.6 is a feature release. Three changes
touch the security surface without closing an item, listed so none is a
surprise:

- *Interpret* can now set five more cell properties — underline,
  strikethrough, vertical alignment, indent and text rotation. Interpret
  only reaches the parts of Excel on a list someone has read and named
  (`SEC.1`, `docs/THREAT_MODEL.md` §1.1); these five were added to that
  list by name, each changes only how a cell looks, and anything the list
  does not name is still refused in words. No new *action* was added.
- *Interpret* can now do four more things for sorting and filtering, each
  added to that same list by name: take a sheet's filter buttons away
  (Excel lets a program only take them away, never add them), and find
  cells already on the sheet — a column of a range, the part of the sheet
  in use, and a range's visible cells. Sorting and filtering were already
  on the list; they now also take a second column and a second condition.
  Nothing here reaches outside the workbook.
- PROLOG now refuses, by name, the Prolog goals that would read from
  outside its own program and tables — `read`, `read_term`, `consult` —
  along with those that print, keep state between answers, or depend on
  the clock. None of them ever ran here; they used to be unknown names
  that quietly found nothing, and now they say why they will not.

**Written down this release, unchanged in behaviour:** writing
`docs/IT_REVIEW.md` found three things no earlier page said plainly.
`Refresh everything.` refreshes a workbook's existing data connections,
which can reach the network, and it is not held back by the `SEC.8` check
on internet-marked workbooks. Uninstalling leaves Frazaro's remembered
consents in the registry (`HKCU\Software\VB and VBA Program
Settings\Frazaro`). And uninstalling a standalone copy runs a hidden
PowerShell script, which security software may flag.

**Still open:** `SEC.3`, `SEC.7`, and two from the 2026-09-08 code
review — `SEC.10` and `SEC.15`. In plain words:
the remembered raw-VBA consent record still lives inside the workbook
(`SEC.10`);
formulas a program writes are not screened for functions that reach the
network (`SEC.15`); and effects like sending mail still run without a
permission prompt (`SEC.7`). `SEC.8` narrows that last one — it gates on
where the *workbook* came from — but does not close it: a phrasebook loaded
into a workbook of your own still reaches those verbs unprompted.

**Assessed and accepted, not fixed:** `SEC.12`, `SEC.14`, `SEC.16` and
`SEC.17`. Each needs a precondition an ordinary install does not meet —
mostly an Excel setting that ships off and that Frazaro never asks you to
turn on. The reasoning for each, and what would reopen it, is written down
rather than left implied.

The authoritative lists, kept current in one place instead of copied into
every release: [`README.md`](../README.md) in plain words, and
[`docs/BETA_REARVIEW.md`](BETA_REARVIEW.md) with the file, line, fix and
disposition for each.

Until these close: **load phrasebooks only from people you would accept a
macro-enabled workbook from — and treat a workbook someone sent you the
same way before you press Interpret.** Frazaro makes no network call and
does not update itself; check the README's *Known open security items*
when you return for a newer build. Vulnerability reports:
`docs/SECURITY.md`. Everything else: `docs/SUPPORT.md`.

## 0.5.5

### What changed

- **PROLOG's type tests are finished.** `0.5.4` gave six — `var?`,
  `nonvar?`, `atom?`, `number?`, `atomic?` and `compound?`. Three more
  join them, and they are the three a real program actually reaches for.

  **`(ground? T)`** succeeds when `T` is completely filled in — no blanks
  anywhere inside it, however deep. `(ground? (order alice Qty))` fails
  while `Qty` is still unfilled and succeeds once it isn't. *Completely*
  is the word to read twice: one blank anywhere inside, at any depth, is
  enough to fail. This is the guard to write before anything that needs a
  finished value: printing it, storing it, comparing it.

  **`(callable? T)`** succeeds when `T` is a name or a structure —
  anything that could stand where a goal stands. A number can't, so
  `(callable? 42)` fails where `(nonvar? 42)` succeeds. That is the whole
  difference between the two, and it is the reason `callable?` exists.

  **`(is-list? L)`** succeeds when `L` really is a list — a chain that
  ends properly rather than trailing off. `(is-list? (list a b c))`
  succeeds; `(is-list? (cons a b))`, which ends in `b` instead of the
  empty list, does not; and neither does a list that is still half
  unfilled.

- **A type test answers; it never stops the query.** This is worth
  stating because the list *operations* behave differently on purpose. If
  you hand `(sum-list L N)` something that is not a list, it stops and
  says so — it cannot do its job without one. `(is-list? L)` on the same
  value simply answers *no*. That is what makes it usable as a guard:

  ```
  (fact (box (list 1 2 3)))
  (fact (box plain))
  (rule (total B N) (is-list? B) (sum-list B N))
  (query (box B) (total B N))
  ```

  gives one row — `(list 1 2 3)` and `6`. The `plain` row is skipped
  quietly instead of stopping the whole query, which is exactly what
  happens if you delete the `(is-list? B)` guard and run it again.

- **They see what a value *is*, not how it was written.** After
  `(= X 1)`, `(ground? X)` succeeds — it follows the value X was given
  rather than reading the letter `X`. The same is true all the way down:
  a list whose tail was filled in somewhere else is still a list.

- **`(integer? X)` and `(float? X)` are reserved, and Frazaro tells you
  why rather than failing quietly.** PROLOG has one kind of number
  today. `3` and `3.0` are not merely equal, they are the same value
  written down, so there is no honest answer to "is this one an integer".
  Rather than ship a test that would give a confident wrong answer — and
  one whose meaning would have to change later — the two names are
  reserved now and refused with an explanation pointing at `(number? X)`,
  the test that does exist.

  **That question is now settled, in the same release.** One kind of
  number is permanent, not a gap waiting to be filled, so `integer?` and
  `float?` stay refused for good rather than pending. What a person
  actually wanted when they reached for `integer?` — "has this got a
  fractional part?" — ships instead as **`(whole? X)`**, under a name
  that promises no type. `(whole? 3)` and `(whole? 3.0)` both succeed;
  `(whole? 3.5)` fails. The refusal now points at it by name.

- **If you write the Prolog spelling, Frazaro still tells you.**
  `(ground X)`, `(callable X)` and `(is_list X)` each stop and name the
  spelling to use instead. Note the last one: Prolog writes `is_list`
  with an underscore, Frazaro writes `is-list?` with a hyphen and a
  question mark, and typing the Prolog form gets you the Frazaro form
  rather than silence.

- **Get the spelling slightly wrong and Frazaro says so.** `sum-list` is
  written with a hyphen; Prolog writes `sum_list` with an underscore. A
  name that asks a question ends in `?`; `is-list` without one is one
  character short of `is-list?`. Each of those used to be an unknown
  predicate — which finds nothing and explains nothing — and now stops
  and names the spelling to use.

  The three it catches (`is-list`, `is_list?`, `sum_list`) are not a list
  someone thought of. They are every spelling you can reach from a real
  name by swapping a hyphen for an underscore or dropping a question
  mark, worked out mechanically over the whole reserved set, which is
  what makes the set complete rather than a guess.

- **PROLOG can say "or", and "if this then that, otherwise the other".**
  Until now the only way to say *or* was to write the same rule twice,
  which works for a whole rule and not at all for one step in the middle
  of a longer one. Two new forms fix that.

  **`(or A B ...)`** succeeds if any of its goals does, trying them left
  to right. Two or more, as many as you like:

  ```
  (rule (contact P) (or (employee P) (contractor P) (visitor P)))
  ```

  **`(if C T E)`** proves `C`; if that works it commits to the first way
  it worked and goes on to `T`, and if it doesn't it does `E` instead.
  The else-goal may be left off — `(if C T)` simply fails when `C` does.

  ```
  (query (if (member X L) (found X) (missing X)))
  ```

  Two things about `(if ...)` are worth knowing before you rely on it.
  It **commits**: once the condition succeeds one way, the other ways it
  might have succeeded are not tried. And the else-goal runs **only when
  the condition never succeeded at all** — if the condition works and the
  then-goal then fails, the whole thing fails rather than falling through
  to the else. Both are what Prolog does, and both are easy to assume
  backwards.

- **Which blanks come back as columns, when the answer had a choice in
  it.** Worth reading once, because the rule is not what you might guess
  and it is the one thing about these forms likely to look like a bug.

  A blank becomes a column of the answer **only if every way of
  succeeding fills it in**. Ask

  ```
  (query (or (p X) (q Y)))
  ```

  and you get a plain `TRUE` or `FALSE`, not two columns. That is
  deliberate: `X` is filled in only when the first branch is the one that
  worked and `Y` only when the second is, so on any given answer one of
  them is still blank — and a column of blanks reported as though it held
  values is worse than no column. Ask about a blank **both** branches
  fill in

  ```
  (query (or (p X) (q X)))
  ```

  and `X` comes back as a real column, one row per branch that succeeded.

  `(if C T E)` follows the same rule with one wrinkle worth knowing: a
  blank filled in by the **condition** counts as filled for the
  then-branch, because the condition's answers carry forward into it —
  but not for the else-branch, which is only ever reached when the
  condition failed and filled in nothing. So in

  ```
  (query (if (link W M) (tag M T) (nope T)))
  ```

  `T` is a column and `W` and `M` are not. Leave the else off, and there
  is only one way to succeed, so all three come back.

- **Why `or` and `if` rather than Prolog's `;` and `->`.** Real Prolog
  writes these `;` and `->`. **`;` is not available here and cannot be**:
  Frazaro's reader has always treated `;` as a comment that runs to the
  end of the line, long before PROLOG existed. That is not a small
  inconvenience — a `;` written mid-rule quietly deletes the rest of that
  line, and on the usual multi-line layout the rule still parses. You get
  a *different rule* rather than an error, and nothing tells you. So `;`
  had to go, and `or` and `if` are the words Frazaro already uses for
  these ideas everywhere else.

  Typing `(-> ...)` or `(\+ ...)` — Prolog's arrow and its negation —
  now gets you a short note naming the form Frazaro uses instead, rather
  than silence. The `\+` one matters most: left unrecognised it would
  have quietly *failed*, and a negation that fails looks exactly like a
  negation that worked.

- **A cut (`!`) inside one rule no longer cancels a cut in the rule that
  called it.** A real bug, present since cut shipped in `0.5.0` and found
  while building the above. If a rule used `!`, and a rule it called
  *also* used `!`, the inner one silently cancelled the outer one — so
  the outer rule kept offering answers it had been told to stop at. Rare,
  because it needs cuts at two levels at once, but wrong whenever it
  happened, and wrong quietly.

- **More reserved words.** Eighteen names join the reserved set, which is
  what lets Frazaro's advice about them always be right: `callable?`,
  `is-list?`, `ground?`, `integer?` and `float?`; the Prolog spellings
  `callable`, `is_list`, `ground`, `integer` and `float`; the three
  near-misses above; `whole?`, the whole-number test described
  earlier; and `or`, `if`, `->` and `\+` from the two control forms. If a
  knowledge base of yours uses one of those as a predicate name, it will
  need renaming — `ground`, `integer`, `float`, `or` and `if` are the
  plausible ones.

  `cons` and `nil` are still **not** reserved, unchanged from `0.5.4`: a
  predicate of your own may still be called that. Nor is `nth1`, which
  looks like a near-miss for `nth` and is not one — Prolog's `nth0` and
  `nth1` count from different places, so guessing which you meant would
  be worse than saying nothing.

- **Arithmetic grew from four operators to seventeen, in all three
  query languages at once.** Until now PROLOG, SQL and DATALOG could add,
  subtract, multiply and divide, and nothing else — no remainder, no
  integer division, no rounding. There is now `mod`, `rem`, `//`
  (integer division), `min`, `max`, `**`, `abs`, `sign`, `sqrt`,
  `truncate`, `round`, `ceiling` and `floor`.

  In PROLOG they are written the way the existing four are:
  `(is X (mod 7 3))`, `(is X (round 2.5))`. In DATALOG they go inside
  `let`: `(let S (abs A))`. SQL spells them as functions —
  `MOD(Salary, 7)`, `ABS(Salary - 95000)`, `ROUND(x)`, `POWER(2, 10)`,
  `DIV(a, b)`. The scalar two-argument minimum and maximum are
  **`LEAST`** and **`GREATEST`** in SQL, not `MIN`/`MAX`: those two are
  already aggregate functions there, and quietly changing what `MIN(x)`
  means would have altered the meaning of queries people have already
  written.

- **`mod` and `rem` both ship, because they disagree and you should not
  have to guess which one you got.** They are identical whenever the two
  numbers share a sign. When the signs differ they part company:
  `(mod -7 3)` is `2` and `(rem -7 3)` is `-1`. `mod` follows the sign of
  the number you divide *by*; `rem` follows the sign of the number you
  divide *into*. Shipping only one under the name `mod` would have been
  right half the time and silently wrong the other half.

- **`round` rounds halves away from zero.** `ROUND(2.5)` is `3`, not `2`.
  Worth stating because the rounding built into the underlying platform
  rounds halves to the nearest *even* number, which would have made
  `ROUND(2.5)` and `ROUND(3.5)` both `4`.

- **Arithmetic that has no answer now says so instead of guessing.**
  The square root of a negative, a negative number raised to a fractional
  power, a remainder or integer division by zero, and a result too large
  to represent are each refused by name, in whichever of the three
  languages you were writing. Previously several of these could surface
  as a raw platform error rather than an explanation.

- **A new release check: `tools/check_prolog_arith_operators.ps1`.** The
  code that actually performs arithmetic is shared by all three query
  languages, and each language separately decides which operators it will
  accept. That is an arrangement where an operator can be added in one
  place and forgotten in another — and the result would not be an error
  message but a *wrong number in a cell*, which looks like an answer.
  This check holds the one operator list, both refusal messages that
  advertise it, both computing functions, and SQL's own function-name
  map against each other, and fails the build if any of them disagree.

- **A new release check: `tools/check_test_assertion_safety.ps1`.** VBA
  evaluates *every* part of an `And`, even when an earlier part has
  already answered no. So a test written as one expression — check the
  answer has three rows, then read the third row — still reads that third
  row when there are only two, and stops with a raw error instead of
  reporting the failure. Harmless every day the test passes; on the one
  day it finds something, the run dies at the exact moment it was about
  to say what broke, and every later test never runs.

  This is invisible in a passing test suite by construction, so nothing
  but a static check can find it. **165 assertions across all four test
  files were carrying it**, and all 165 are fixed. The check now runs at
  every release and holds each file at zero — and fails just as loudly if
  a file comes in *under* its recorded number without the number being
  lowered too, so the ground gained cannot quietly be given back.

  It also catches the half-fixed version, which is the one that would
  have bitten: a test can be repaired where it checks the answer and left
  reading past the end of it where it *reports* the answer — and the
  report is built every single time, pass or fail.

  And it catches the opposite mistake: a test that expects an answer
  Frazaro can no longer give. When a value's printed form changes, every
  test naming the old form has to change with it — that happened once and
  two were missed by hand. The check now knows which forms are retired,
  so it lists them instead of leaving it to memory.

  Nothing here changes what Frazaro does. It changes what happens on the
  day something else goes wrong: you get told, instead of the report
  being destroyed by the test that was about to make it. The rewrite was
  checked against VBA's own rules for every shape a result can take,
  proving each replacement means exactly what it replaced, and both the
  check and that proof were mutation-tested rather than assumed to work.

### Known open security items

**Closed this release:** none — 0.5.5 is a feature release and touches no
security item.

**Still open:** `SEC.3`, `SEC.7`, and two from the 2026-09-08 code
review — `SEC.10` and `SEC.15`. In plain words:
the remembered raw-VBA consent record still lives inside the workbook
(`SEC.10`);
formulas a program writes are not screened for functions that reach the
network (`SEC.15`); and effects like sending mail still run without a
permission prompt (`SEC.7`). `SEC.8` narrows that last one — it gates on
where the *workbook* came from — but does not close it: a phrasebook loaded
into a workbook of your own still reaches those verbs unprompted.

**Assessed and accepted, not fixed:** `SEC.12`, `SEC.14`, `SEC.16` and
`SEC.17`. Each needs a precondition an ordinary install does not meet —
mostly an Excel setting that ships off and that Frazaro never asks you to
turn on. The reasoning for each, and what would reopen it, is written down
rather than left implied.

The authoritative lists, kept current in one place instead of copied into
every release: [`README.md`](../README.md) in plain words, and
[`docs/BETA_REARVIEW.md`](BETA_REARVIEW.md) with the file, line, fix and
disposition for each.

Until these close: **load phrasebooks only from people you would accept a
macro-enabled workbook from — and treat a workbook someone sent you the
same way before you press Interpret.** Frazaro makes no network call and
does not update itself; check the README's *Known open security items*
when you return for a newer build. Vulnerability reports:
`docs/SECURITY.md`. Everything else: `docs/SUPPORT.md`.

## 0.5.4

### What changed

- **PROLOG can now ask what kind of thing a value is.** Six new goals —
  `var?`, `nonvar?`, `atom?`, `number?`, `atomic?` and `compound?` — each
  take one term and succeed or fail depending on its shape.
  `(number? Salary)` succeeds when `Salary` has been bound to a number,
  `(var? X)` succeeds only while `X` is still unfilled, `(compound? T)`
  when `T` is a structure like `(name Alice)` rather than a single value.
  They are the ordinary Prolog guards, and until now a rule had no way to
  check that what it received was the kind of thing it knew how to
  handle.

  They never change anything — a type test looks at a value and answers.
  It cannot fill in a blank, so it adds no column to your results.

  **The question mark is deliberate, and it is not decoration.** In
  Prolog you write `atom(X)`, but Frazaro's PROLOG is written in
  parentheses, where `(atom bob)` looks exactly like a piece of *data* —
  `(color red)`, `(name Alice)` and `(f a)` are all ordinary data written
  in that same shape. Prolog doesn't have that problem because its
  grammar tells a question apart from a value; ours doesn't, so the name
  has to. The question mark also matches what Frazaro already does
  elsewhere: its macro layer has long spelled its questions `null?`,
  `eq?` and `equal?` beside `car`, `cdr`, `cons` and `list`. A name that
  asks something ends in `?`; a name that produces something doesn't —
  which is why `between` below has none.

  **If you write the Prolog spelling, Frazaro tells you.** `(atom X)`
  doesn't quietly find nothing; it stops and says that this type test is
  spelled `(atom? X)`. All six work that way, and none of the six bare
  names can be used for a predicate of your own, so the advice can never
  be wrong.

- **`(between Low High X)` counts.** With `X` unfilled it produces every
  whole number from `Low` to `High` in turn, so a query can range over
  1 to 10 without ten hand-written facts. With `X` already filled it
  tests instead: `(between 1 10 5)` simply succeeds. Both bounds may be
  arithmetic, so `(between 1 (+ N 1) X)` works.

  If `Low` is greater than `High` the range is empty and the goal finds
  nothing — that is an ordinary "no rows", not an error, so a range
  computed from your data can safely come out empty.

  **A limit worth knowing before you meet it: the range can span at most
  119 values.** A whole query gets a fixed budget of resolution steps,
  and each generated value spends one. Ask for more and Frazaro refuses
  up front and tells you the range was too wide — deliberately, so that
  a wide range never gets reported as the *other* thing that exhausts
  that budget, a rule that calls itself forever. Those are different
  mistakes and now have different messages. Testing a single value is
  not affected, so `(between 1 1000000 5)` succeeds normally.

- **What the two are for, together.** A rule can now check what it was
  handed before doing arithmetic on it, and a query can feed it a range
  instead of a table:

  ```
  (rule (halved N H) (number? N) (is H (/ N 2)))
  (query (between 1 5 X) (halved X Y))
  ```

  That spills five rows — 1 through 5 beside their halves. The guard is
  what makes the rule safe to call with anything at all: without
  `(number? N)`, asking for `(halved eng H)` stops the entire query with
  an arithmetic refusal, because `eng` cannot be divided. With the guard,
  that call simply doesn't match, and the rest of the query carries on.
  That is what a type test is *for*, and until this release there was no
  way to write one.

- **Text that looks like a number is still text, and now says so.** A
  cell containing `42` typed as text is not the number 42 in PROLOG, and
  never has been — `=` and `==` have always treated the two as different
  values. The new goals follow that same rule rather than inventing a
  second one: `(atom? "42")` succeeds and `(number? "42")` does not, and
  `(between 1 10 "5")` is refused with a message that says plainly that
  a text cell reading 5 is not the number 5.

- **Comparing a text cell to an unquoted name no longer answers
  silently.** This is the one behaviour change in this release that can
  affect a program that used to run.

  A text cell reading `eng` and the bare word `eng` written in a query
  are different values in PROLOG — that has always been true, and it is
  still true. The problem was that nothing said so. Asking
  `(\= Dept eng)` — "is this department something other than eng" —
  answered **yes for every row of the table**, because the cell's value
  and the word you typed were never the same thing to begin with. The
  answer was correct about the values and useless as an answer, and
  there was no way to tell that had happened.

  Those four comparisons — `=`, `\=`, `==`, `\==` — now stop and explain
  when the only difference between the two things being compared is the
  quoting:

  ```
  the text "eng" and the name eng are different things in PROLOG - a
  text cell keeps its quotes, so if you meant the cell's own value
  write it as "eng".
  ```

  It is deliberately narrow. Two values that genuinely differ still
  compare quietly, exactly as before, so ordinary filtering is
  untouched. And it applies **only** where you explicitly asked whether
  two things are the same — never while Frazaro is matching rules
  against facts, because a query that finds a real answer must never be
  stopped by a near-miss against some *other* fact it was not asking
  about.

  The same message appears for a text `42` against a numeric `42`, where
  it says "number" rather than "name".

- **And a query that finds nothing at all now tells you why, if the
  reason is that quoting.** The same mistake shows up a second way: not
  as a comparison that answers oddly, but as a query that just comes back
  empty. `(query (emp N eng))` against a table whose department column is
  text used to return nothing and say nothing, and an empty result is the
  hardest thing to debug because it looks the same whatever caused it.

  Frazaro now checks, **only when a query found no rows whatsoever**,
  whether one of the things you asked for differs from something it
  stored by nothing but the quoting — and if so, says that instead of
  handing back a blank.

  It runs after the search, never during, so it cannot affect a query
  that works: if your query finds even one row, this check does not
  happen at all. Adding a fact that matches makes the message disappear.
  And an empty result with no such near-miss in it stays exactly as it
  was — empty, and silent, because sometimes the honest answer is that
  there is nothing there.

  Two cases it does not catch, worth knowing so the silence is not
  mistaken for a clean bill of health: a mismatch that only exists inside
  a rule's body, and one that only appears after an earlier part of the
  query has filled in a variable. Both need bookkeeping during the search
  that would slow down every query to help a few, so they are left for a
  later release.

- **A query no longer loses a column when your data is shaped like a
  goal.** If a fact stored a value such as `(not bob)` or `(atom? bob)` —
  ordinary data that happens to be written in the same shape as a
  Frazaro goal — a query reading it found the value correctly and then
  left it out of the result. One column where two were due.

  This one is worth calling out because of how it failed: nothing was
  reported, and the answer that came back was not empty or wrong-looking,
  just *narrower* than it should have been. A missing row is obvious; a
  missing column is easy to read straight past. Fixed, and both columns
  now appear.

- **A release check learned to look both ways.** PROLOG refuses to let
  you define a predicate with a reserved name, and a static check has
  been holding three places to agreeing on which names those are. It
  turned out to be checking only one direction — it would catch a name
  that was reserved but did nothing, and miss a name the solver acted on
  without ever reserving it, which would let you define a predicate that
  is then silently ignored. Nothing shipped had that fault; the check
  simply could not have caught it. It now checks both directions, and
  was verified by deliberately introducing the fault to confirm it is
  caught.

- **PROLOG has lists, and `findall` stops being a dead end.** Until now
  `findall` handed you a bag of answers and there was nothing you could
  do with it. You could put it in a cell and read it. You could not count
  it, add it up, pick the third one out of it, or ask whether something
  was in it. That was the largest missing piece in the engine, and it is
  the piece that made `findall` — the goal that gathers everything
  matching a pattern — worth much less than it looks.

  Six new goals: `(length L N)`, `(member X L)`, `(nth N L X)`,
  `(append A B C)`, `(reverse L R)` and `(sum-list L N)`. The one most
  people will reach for first:

  ```
  (fact (sale north 10)) (fact (sale north 20)) (fact (sale south 30))
  (query (findall Amount (sale north Amount) Bag) (sum-list Bag Total))
  ```

  That gathers every northern sale and totals it — 30 — in one query,
  which simply could not be written before.

- **Most of these goals run in more than one direction.** That is the
  part worth knowing, because it is what makes them worth having rather
  than being six functions with awkward spelling.

  `(member X L)` **tests** membership when `X` is already filled in, and
  **produces one row per element** when it is not. `(nth N L X)` picks
  the `N`th element when you name a position, and walks the whole list,
  position beside element, when you leave `N` blank. `(length L N)` and
  `(sum-list L N)` compute a count or a total when `N` is blank and
  **check** one when it is not.

  `(append A B C)` is the one that goes furthest. Given two lists it
  joins them. Given the *result* and either half, it hands back the
  other half — so `(append (list a) Rest Whole)` drops a known prefix,
  and `(append Front (list z) Whole)` drops a known suffix.
  Given only the result, it produces **every way the list could be split
  in two**, one row per split, both ends included. None of that is extra
  machinery; it is the same goal read in different directions, which is
  what a logic language is for.

  What it will not do is work backwards from nothing. `(append A B C)`
  with all three blank has nothing to join and nothing to split, and is
  refused by name rather than left to find nothing.

- **How a list is written, and why it is not `[a, b, c]`.** Write a list
  as `(list a b c)`. The empty list is `nil`.

  Square brackets are not available, and the reason is worth knowing
  rather than guessing at: Frazaro's reader treats `[`, `]` and `|` as
  ordinary letters, exactly like `a` or `x`. Writing `[H|T]` would not
  produce a list — it would produce one long word spelled `[H|T]`.
  Teaching the reader about brackets means changing it for all five of
  Frazaro's languages at once, which is a far larger change than this
  one.

  Underneath, a list is built from pairs — `(cons Head Tail)` — and
  `(list a b c)` is shorthand for `(cons a (cons b (cons c nil)))`. You
  can write either; they are the same list, not two kinds of list. The
  long form is what makes **taking a list apart** possible, because a
  pair is an ordinary term and matching is what this language already
  does:

  ```
  (query (findall X (color X) Bag) (= Bag (cons First Rest)))
  ```

  `First` is the first colour and `Rest` is everything after it. The same
  works in a rule's head, so a rule can be written to match only
  non-empty lists. That is the whole trade: `(list …)` to write one down,
  `(cons …)` to pull one apart.

  One thing `(list …)` is not is a goal. It builds a value, so it belongs
  in an argument. Writing `(query (list a b))` on its own stops and says
  so rather than quietly finding nothing.

- **This changes what a `findall` bag looks like in a cell.** A bag of
  three colours used to display as `(red green blue)`. It now displays as
  `(list red green blue)`. If you have a sheet that reads a bag as text,
  that text has changed.

  The old display was shorter by two characters and was also a small lie:
  you could not paste `(red green blue)` back into a program and get the
  same list — Frazaro would read it as *a thing called red with two
  parts*. The new display reads back as exactly the list it prints, which
  is the property the old one lacked.

  A list is only ever displayed this way when it really is a list. A pair
  whose tail is not a list — `(cons a b)`, which is a perfectly legal
  term and not a list at all — displays as itself, so the display can
  never make something look like a list that is not one.

- **The empty list is `nil`, and that fixed an old wrong answer.**
  A `findall` that finds nothing used to hand back `()`, and asking
  `(compound? Bag)` about it answered *yes* — because internally it was
  an empty structure. Standard Prolog says the empty list is a simple
  value, not a structure. Now that it is `nil`, `(compound? Bag)` answers
  *no* and `(atomic? Bag)` answers *yes*, which is the standard answer.
  Nothing in the type tests changed to make that happen.

- **These goals do their work in one step, on purpose.** A whole query
  gets a fixed budget of resolution steps. Written the traditional way —
  as Prolog rules that call themselves — `length` and `append` would
  spend one step per element and run out of budget on a list of about a
  hundred, which is exactly the size a real `findall` bag reaches. So
  they are built into the engine instead: counting, reversing and summing
  a list cost one step no matter how long it is. `member`, `nth` and
  `append` still cost one step per answer they hand back, because each of
  those really is a separate answer.

- **When something is not a list, Frazaro says so rather than finding
  nothing.** `(length (color red) N)` does not quietly return no rows; it
  stops and tells you it needs a list, and shows you what a list looks
  like. That includes a half-built list — `(cons a T)` where `T` has not
  been filled in yet — which some Prologs would complete for you and
  Frazaro deliberately refuses, because a query that quietly finds
  nothing is indistinguishable from one that correctly found nothing.

  Seven names are now reserved and cannot be used for your own
  predicates: `length`, `member`, `nth`, `append`, `reverse`,
  `sum-list` — and `list`, which is reserved because it is the shorthand
  marker rather than because it is a goal. `member` is the one worth
  flagging, since it is a natural name for a fact about people.

  `cons` and `nil` are **not** reserved. They are ways of writing data,
  so a predicate of your own may still be called `cons`.

### Known open security items

**Closed this release:** none — 0.5.4 is a feature release and touches no
security item.

**Still open:** `SEC.3`, `SEC.7`, and two from the 2026-09-08 code
review — `SEC.10` and `SEC.15`. In plain words:
the remembered raw-VBA consent record still lives inside the workbook
(`SEC.10`);
formulas a program writes are not screened for functions that reach the
network (`SEC.15`); and effects like sending mail still run without a
permission prompt (`SEC.7`). `SEC.8` narrows that last one — it gates on
where the *workbook* came from — but does not close it: a phrasebook loaded
into a workbook of your own still reaches those verbs unprompted.

**Assessed and accepted, not fixed:** `SEC.12`, `SEC.14`, `SEC.16` and
`SEC.17`. Each needs a precondition an ordinary install does not meet —
mostly an Excel setting that ships off and that Frazaro never asks you to
turn on. The reasoning for each, and what would reopen it, is written down
rather than left implied.

The authoritative lists, kept current in one place instead of copied into
every release: [`README.md`](../README.md) in plain words, and
[`docs/BETA_REARVIEW.md`](BETA_REARVIEW.md) with the file, line, fix and
disposition for each.

Until these close: **load phrasebooks only from people you would accept a
macro-enabled workbook from — and treat a workbook someone sent you the
same way before you press Interpret.** Frazaro makes no network call and
does not update itself; check the README's *Known open security items*
when you return for a newer build. Vulnerability reports:
`docs/SECURITY.md`. Everything else: `docs/SUPPORT.md`.

## 0.5.3

### What changed

- **`SEC.8` — a workbook from the internet can no longer reach outside
  itself.** Office has blocked macros in files that came from the
  internet since 2022. That block reads the Mark-of-the-Web that Windows
  puts on a downloaded or emailed file, and it applies to macros — VBA
  code. A Frazaro program is not a macro: it lives in the cells. So a
  plain `.xlsx` someone mails you could carry a complete program, and
  after the ordinary "Enable Editing" click Frazaro would run it with the
  add-in's own privileges. Office's protection had never applied to it,
  because from Office's point of view there was nothing there to protect
  you from.

  Frazaro now reads that same mark itself, and refuses the things that
  reach outside the workbook: opening or saving a file, saving a copy,
  printing, exporting a PDF, composing an Outlook email, and
  password-protecting or unprotecting a sheet. Everything else runs
  normally — reading and writing cells, formatting, formulas, loops, the
  whole ordinary business of a program. A workbook from the internet
  still opens, still calculates, and can still be edited exactly as
  before. It just cannot reach off the page.

  The refusal names the thing the program tried to do, so you find out
  what a workbook wanted rather than only that something was blocked.

  **Clicking "Enable Editing" does not grant this.** Excel shows its own
  yellow banner on a file from the internet — that bar is Excel's, not
  Frazaro's, and it governs whether you can type in the sheet. Frazaro's
  check is separate and happens later, when a program actually tries to
  reach outside the workbook. Enabling editing leaves the file's origin
  mark exactly where it was, which is why the two decisions stay
  independent: you can read and edit a workbook someone sent you without
  also agreeing that its program may email, print, or save files. Only
  unblocking the file in Windows does that.

  **To allow it, you unblock the file in Windows** — close the workbook,
  right-click the file in File Explorer, choose Properties, tick
  *Unblock*, then reopen it. Frazaro deliberately offers no button of its
  own for this. That is the whole point of the design: a workbook that
  arrives from outside must not be able to carry its own permission slip,
  and anything Frazaro stored could be forged or shipped inside the
  workbook itself. Windows' own checkbox is the one channel a mailed file
  cannot reach.

  Two limits worth knowing, both deliberate. A workbook opened straight
  from a `https://` SharePoint address refuses external effect too:
  Windows cannot record an origin mark in that kind of location, so
  Frazaro cannot tell where the file came from, and it does not guess.
  (A OneDrive folder that syncs to your own disk is an ordinary local
  folder and is not affected — that is the common case.) The workaround
  is to save a local copy. And a file with no mark at all is treated as
  local, because an ordinary file you made yourself has no mark either
  and the two are genuinely indistinguishable — the protection comes from
  the mark being *present*, never from it being absent.

- **A new release check: `tools/check_sec8_provenance_gate.ps1`.** The
  self-test suite does no Office automation and cannot manufacture a file
  that claims to be from the internet, so it can check every part of the
  *decision* but never the call sites. This static check runs at every
  release and fails it if any of the nine external-effect sites loses its
  guard, or if the one line that reads the workbook's origin goes
  missing. It is mutation-tested in both directions rather than assumed
  to work, and it found a site the audit had missed on its first run.
  What it cannot do is prove the guard *functions* against a real marked
  workbook — only Excel can do that, so that rests on a live test.

- **Email problems now tell you what went wrong instead of dropping you
  into the code editor.** If Outlook was not available, or an attachment
  path did not exist, an email sentence did not report that — it stopped
  the program with Visual Basic's own `Run-time error '5'` dialog, the one
  with a *Debug* button. The message Frazaro meant to show you ("Could not
  start Outlook to create the email") existed the whole time and never got
  the chance to appear. This affected every release that has had the email
  sentence, and needing no Outlook installed is all it took to trigger it.

  The cause is a VBA quirk this project had already documented and proved
  with a standalone test: the mechanism the interpreter used to reach that
  particular helper does not carry an error back to the code that would
  have caught and displayed it. The email helper now uses a direct call
  instead, so its messages arrive the way every other refusal in Frazaro
  does.

  **Not fixed in this release, and named so it is not mistaken for
  shipped:** eight other helpers still reach you the same wrong way when
  they fail — an unrecognised colour, a missing key, and six pivot-table
  and worksheet operations with an unrecognised option. Those show
  Visual Basic's dialog rather than a Frazaro message. Only the email
  helper is fixed here, because only it was in the way of `SEC.8`; the
  rest are recorded in
  [`docs/BETA_REARVIEW.md`](BETA_REARVIEW.md) with the full list rather
  than fixed in a hurry alongside a security change.

- **A build defect found by a new release check: `VlaSlice` was never
  shipped.** Frazaro keeps two lists of modules — one for what a built
  add-in contains, one for what the development workbook reloads — and
  nothing had ever checked that they agree. `VlaSlice`, a small internal
  class the language core names directly, was in the second list and not
  the first, so a freshly built add-in would not have contained it at
  all. It has been in that state since `0.5.0`. It is now in both lists.

  This is the ninth time this project has made the same mistake, and the
  first time a machine caught it rather than a person hitting the
  resulting error. `tools/check_devrig_mods_parity.ps1` now runs at every
  release and fails it if either list is missing something the other has,
  in either direction — the more dangerous direction being a module the
  development workbook compiles happily while a built add-in would not,
  which is exactly what stayed hidden here. Modules that genuinely should
  not ship (the test suites, the builder itself) are listed in the check
  with a reason beside each. It is mutation-tested in both directions.

- **`SEC.13` — Word documents are no longer opened with macros enabled.**
  *Import Program File…* accepts Word documents, and it opened them
  through Word automation without setting Word's own
  `AutomationSecurity`. Word's default in that mode is *Low*, so a
  `.docm` carrying an `AutoOpen` or `Document_Open` macro ran that macro
  silently the instant Frazaro read the text out — no Trust Center
  prompt, because a document opened by automation does not get one. This
  was a live, one-click path in every shipped edition, on the menu and
  the ribbon both, and worse than the audit first recorded: the import
  router matches `.docm` by name, not only `.docx`/`.doc`.

  Frazaro now force-disables macros for the duration of the read, and the
  guard is deliberately set *after* the error handler is armed, so if it
  cannot be set the import refuses rather than opening the document
  unguarded. Because Frazaro reuses a copy of Word you already have open
  rather than always starting its own, it captures your Word's previous
  setting and puts it back afterwards — an application it does not own is
  handed back as it was found. If that restore should ever fail it stays
  quiet on purpose: the failure leaves Word *more* cautious than before,
  never less, and a Word restart clears it.

  Word documents still import exactly as they did — the text, the
  typography cleanup, everything. The only thing that changed is that a
  document's own macros no longer get to run on the way in.

  If you followed the previous advice in the README (*"import only Word
  files you wrote yourself, or paste the text instead"*), you no longer
  need to. That advice has been removed.

  **Not in scope, and named so it is not mistaken for shipped:** Frazaro
  still does not *ask* you before opening a document you point it at.
  Consent prompts are `SEC.7`/`SEC.8`'s subject and remain open.

- **Importing a Word document can no longer appear to hang Excel.** When
  Frazaro starts its own copy of Word to read a document (rather than
  reusing one you already have open), that copy is invisible. If Word
  decided to *ask* you something about the file rather than simply fail
  — a damaged document, a file-conversion prompt — the question appeared
  on a window you could not see or click, and Excel looked frozen with no
  way forward but Task Manager. Frazaro now tells the copy it starts not
  to raise alerts, so a document Word dislikes comes back as the ordinary
  refusal message instead of a hidden prompt.

  A copy of Word you already had open is deliberately left alone. Its
  windows are visible, so its questions are answerable — and silencing
  alerts in an application Frazaro did not start would cost you warnings
  you should see. That is the opposite direction of failure from the
  macro guard above, which is why the two are treated differently.

  Found while writing the live test for `SEC.13` rather than from a
  report: it never actually fired during testing. It is fixed as a
  hazard, not as an observed fault.

- **A new release check: `tools/check_word_automation_security.ps1`.**
  The self-test suite does no Office automation at all, so nothing in it
  could ever have caught this or its return. A static check now runs at
  every release and fails it if any code that opens a Word document does
  not force-disable macros first, in that same procedure, before the
  open. It is mutation-tested in both directions rather than assumed to
  work. What it cannot do is prove the guard *functions* — only Word can
  do that, so that rests on a live test, with a reproducible fixture
  recipe recorded in `tools/sec13_word_fixture.md`.

- **`SEC.11` — the fingerprint that remembers your consent is now a real
  one.** When a phrasebook contains `raw` — VBA written directly into a
  grammar file — Frazaro asks before loading it, and can remember your
  answer. What it remembers is tied to a fingerprint of that file's exact
  contents, so that editing the phrasebook at all asks you again.

  The fingerprint was too weak for the job. It was a simple arithmetic
  checksum, and checksums of that kind can be *aimed*: someone who wanted
  a different phrasebook to carry your fingerprint could adjust a couple
  of characters inside a comment until the numbers matched. Your "yes" to
  a file you had read could then have been silently inherited by a file
  you had never seen. It is now SHA-256, the same standard used for
  software signatures, where aiming at an existing fingerprint is not
  something anyone knows how to do.

  **You will be asked once more for phrasebooks you had already
  approved.** Old answers were filed under the old fingerprint and cannot
  be matched to the new one. Being asked again is the safe direction to
  fail, so nothing tries to convert them; the old entries are simply left
  alone and ignored.

  Two things deliberately did *not* change. The fingerprint still ignores
  spaces, tabs and line breaks, so re-indenting a phrasebook, or opening
  one that was saved on a different operating system, still counts as the
  same file rather than sending you back through the question. Changing
  what a phrasebook *says*, by even one character, still does.

  And exported *Expanded Phrasebook* files you already have keep
  working. The freshness check reads the older form, confirms the file is
  current, and tells you the next export will upgrade it. A re-exported
  file carries the new form, written out as `sha256:` followed by the
  digest so the two generations can never be mistaken for one another.
  Nothing you already have needs regenerating.

  Built without depending on anything being installed. The obvious route
  was to borrow Windows' own cryptography through .NET. Measured on the
  development machine, that turned out to fail outright — the component
  is registered against a version of .NET that Windows 11 no longer
  installs by default — so a phrasebook would have become unloadable on
  an ordinary machine. Frazaro now computes SHA-256 itself, in about 150
  lines, which works the same everywhere and can be checked completely by
  the self-test suite against the published standard test values.

- **A new release check: `tools/check_hash_twin.ps1`.** The fingerprint is
  computed in two places — in Frazaro itself, and in the release script
  that verifies an exported phrasebook is current. The two must agree
  exactly, and until now the only thing keeping them in step was a comment
  saying so. This project has been bitten nine times by that same shape.
  Both sides are now pinned to the same published test values, so either
  one drifting fails a release rather than being noticed later. The two
  were also checked against each other on the real 89,446-byte English
  phrasebook and produce the identical fingerprint.

- **`SEC.9` — a phrasebook has to be approved on this computer before it
  can replace the built-in grammar.** A phrasebook decides what your
  sentences *mean*. Frazaro used to prefer a grammar file sitting next to
  the workbook you had open over its own built-in copy, and it would
  silently reload any phrasebook path a workbook remembered — including
  paths on other machines. Between them, a workbook could quietly decide
  what every sentence in it did.

  This was not theoretical. On 2026-09-08 an old `english.vla` left over in
  a Downloads folder was picked up ahead of the add-in's own copy, simply
  because the workbook being opened was in that folder too. It failed
  noisily, but only by luck: that copy was old enough not to know a word the
  program used. A phrasebook that was merely *different* rather than *older*
  would have loaded without a word and changed what the program did.

  Frazaro now asks, once, naming the file, before using a phrasebook that
  did not come with it. Your answer is remembered **on this computer**,
  not inside the workbook — a workbook someone sends you cannot arrive with
  its own permission already granted, because the permission was never
  something a workbook could carry. Choosing a phrasebook yourself through
  *Load Phrasebook* counts as the answer, so picking a file never asks you
  about it a second time.

  Saying no is safe and is not a dead end: Frazaro simply uses its own
  built-in grammar, which is complete. The answer is remembered either way,
  so you are not asked again on every command — and if the file itself
  changes later, you are asked again, because the answer was about the file
  you were shown, not about its name.

  **Network and web locations are described, never quietly contacted.** If a
  workbook asks for a phrasebook on a network share, the question says so
  and warns that opening it would hand your Windows sign-in to that server.
  Nothing touches the location until you say yes — not even a check for
  whether the file exists, which is itself enough to leak that sign-in.

  **Changing your mind: *Forget Phrasebook Approvals*,** in the Utilities
  group. It lists every answer this computer has recorded and clears them
  all, so the next time each phrasebook is used you are asked again. Your
  answers are otherwise kept for good, which is deliberate — a phrasebook
  you declined stays declined rather than asking you the same question
  every time you open Excel, because a dialog that keeps reappearing is one
  people learn to click through without reading.

  Your recorded answers also appear in *Copy Diagnostic Report*, so if a
  sentence stops being understood you can see whether a phrasebook it
  needed was declined. That matters because the symptom on its own is
  indistinguishable from a typo: without it, Frazaro would just say it does
  not understand the sentence and never mention the phrasebook.

- **A new release check: `tools/check_sec9_phrasebook_gate.ps1`.** The
  self-test suite can check the whole decision — whether a path is remote,
  whether it belongs to Frazaro itself — but it cannot click a dialog or
  read the saved answers, so the places that *call* the check are where this
  could quietly stop working. A static check now runs at every release and
  fails it if either loader loses its gate, if the two decision functions
  are removed, or if the approval is ever moved to run after the
  file-existence probe rather than before it. That last one is the one that
  matters: reordering those two lines would restore the credential leak
  while leaving every visible behaviour, and every test, exactly as it was.
  It is mutation-tested in both directions rather than assumed to work.

- **Sixteen things a program can get wrong now say so, instead of dropping
  you into the code editor.** Type a colour Frazaro does not recognise, ask
  for a key that was never stored, or name a pivot table that is not there,
  and until now Excel's own *Run-time error '5'* box appeared, with a
  **Debug** button that opened the VBA editor at a line of Frazaro's
  internals. Frazaro had written a perfectly clear explanation for each of
  these — it just never reached the screen. You now get the ordinary Frazaro
  message saying what was wrong with what you wrote: *'notacolor' is not a
  color - use "#RRGGBB", like "#FF69B4"*, or *there is nothing stored at key
  'no-such-key'*, or *no pivot table named 'nosuchpivot' in this workbook.*

  The cause was one mechanism, not sixteen separate bugs. Frazaro reaches
  most of its built-in helpers through a general-purpose Excel facility
  that, it turns out, does not carry an error back to the code that asked
  for it. Any helper whose job includes saying no was therefore unable to
  say no. The helpers that only compute something were unaffected, which is
  why this took so long to notice: the failure was invisible until you made
  a mistake.

  Eight of the sixteen were found by hand. The other eight were found by the
  release check below, and had been missed — they refuse a misspelled pivot
  table name through a shared piece of code rather than in their own, which
  is exactly the kind of thing a person reading down a list does not see.

- **A second fix underneath it: Frazaro no longer decides whether something
  is one of its helpers by trying it and seeing what happens.** It now checks
  the name against the list of helpers first. The old approach could not tell
  "that is not a helper at all" apart from "that is a helper, and it is
  refusing" — so a deliberate refusal could have been reported as *"'vlacolor'
  is not a form..."*, naming the wrong problem with complete confidence. Being
  told the wrong thing firmly is worse than being told nothing, and this
  removes the possibility rather than making it less likely. A genuinely
  unknown name still gets exactly the same "not a form, place helper, dotted
  global, built-in, or VLA_Runtime helper" message it always did.

- **A new release check: `tools/check_runtime_raise_dispatch.ps1`.** The
  boundary this fix relies on — a helper that can refuse must be called the
  direct way — was being kept in someone's head, and had already slipped
  three times, each time found by a user hitting the crash. The check now
  works it out from the source: it reads every helper, follows the shared
  code they call, and fails the release if any helper that can refuse is
  still reached the broken way. It was written before the fix, so its first
  run listed exactly the work to do, and it is mutation-tested in both
  directions rather than assumed to work. It is what found the eight the
  hand count missed.

- **`PROLOG.7` — you can now compare two numbers in a rule.** PROLOG could
  already *calculate* — `(is Total (+ X Y))` works out a value and gives it
  a name. What it could not do was *test* one number against another. There
  was no way to write "salary over 80000", so the staffing example in the
  README had to match an exact department instead of a threshold, which is
  not what anyone actually wants to ask.

  The six comparisons now work as goals in their own right: `<`, `>`, `=<`,
  `>=`, `=:=` (equal) and `=\=` (not equal). You write them like any other
  goal in a rule body or a query:

  ```
  (rule (well-paid Name) (employee Name Salary) (> Salary 80000))
  ```

  A comparison is a question, not a calculation. It either succeeds and the
  search carries on, or it fails and that row simply isn't in the answer —
  it never invents a value or fills in a variable. Both sides can be
  arithmetic, so `(> (+ Base Bonus) 80000)` is fine.

  **A refusal now names the form you actually wrote.** Comparisons share
  the machinery that `(is ...)` uses to work out each side, and that shared
  code used to say "(is ...)" in every complaint it made. So a program
  containing `(> Salary 80000)` and no `(is ...)` at all could be told its
  problem was with `(is ...)` — pointing at a form the author never typed.
  Five separate messages did this. They now name whichever form is really
  running, and a check runs on every release to keep it that way. Nothing
  about the wording changed for `(is ...)` itself.

  The six symbols are now reserved, so they can't be used as your own
  predicate names — the same rule that already applies to `is`, `not`,
  `findall` and `!`. Unification (`=`) and structural equality (`==`) are a
  separate item, built next (below); `=:=` here is numeric equality only.

- **`PROLOG.8` — you can now match two things against each other in a
  rule.** Until now a variable only ever picked up a value one way: by
  lining a goal up against a stored fact. There was no way to say, in the
  middle of a rule, "let X be this" or "only if these two are different".
  Four goals now do that:

  ```
  (rule (corner C) (= C (point 0 0)))
  (rule (rival A B) (player A) (player B) (\= A B))
  ```

  `=` **matches, and fills in blanks while it does.** `(= X 1)` gives X the
  value 1. It works in both directions and reaches inside structures, so
  `(= (point X 7) (point 3 Y))` sets X to 3 and Y to 7 in one step.

  `\=` **succeeds when two things do NOT match** — the usual way to say
  "these must be different". It fills nothing in, whichever way it turns
  out.

  `==` **and** `\==` **ask a stricter question: are these already the same
  thing?** They never fill anything in. `(== X 1)` is false when X is still
  blank — X *could* become 1, but it isn't 1 yet — where `(= X 1)` would
  make it so. That difference is the whole reason both exist: use `=` when
  you want to set something up, `==` when you want to check it without
  changing anything.

  **These are not the number comparisons.** `(= 2.0 2)` is false: `=`
  matches things as written, and `2.0` is not written the same way as `2`.
  If you mean "the same number", that is `=:=` from `PROLOG.7`. The same
  goes for `==`.

  **Refusals name the goal you actually wrote.** Writing `(\= 1)` tells you
  about `(\= ...)` — not about `(= ...)`, `(not ...)` or `(is ...)`. `\=`
  means the same thing as "not equal to", and the shortest way to build it
  would have been to quietly rewrite it into `(not (= ...))`, but then your
  mistake would have been reported against a form you never typed. It is
  built directly instead, so the message can name what you wrote. This is
  the same principle `PROLOG.7` applied to the shared arithmetic messages.

  **Matching text that came from a table: quote it.** A word in a cell is
  stored as *text*, and a bare word in a query is a *name* — they are not
  the same thing, so they do not match. If your table has a `Dept` column
  reading `eng`, write `(== D "eng")`, with the quotes. Without them the
  test quietly succeeds on every row for `\=`, and on none for `==`, and
  both answers are technically right — you asked about a name, not about
  the text in the cell. Numbers need no quotes; this applies to text only.
  The rule is not new — it is what stops a cell reading `Alice` being
  mistaken for a blank waiting to be filled in — but these four goals are
  the first ones that make comparing against a written-out value an
  everyday thing to do, so it is worth saying here.

  All four symbols are now reserved and can't be used as your own predicate
  names, and the refusal that says so lists them. A release check now holds
  three things to agreeing about that list: what is refused as a name, what
  the solver actually runs, and what the message tells you — so a name
  can't end up forbidden but inert, or advertised but not really reserved.

### Known open security items

**Closed this release:** `SEC.8`, `SEC.9`, `SEC.11` and `SEC.13` — see above.

**Still open:** `SEC.3`, `SEC.7`, and two from the 2026-09-08 code
review — `SEC.10` and `SEC.15`. In plain words:
the remembered raw-VBA consent record still lives inside the workbook
(`SEC.10`);
formulas a program writes are not screened for functions that reach the
network (`SEC.15`); and effects like sending mail still run without a
permission prompt (`SEC.7`). `SEC.8` narrows that last one — it gates on
where the *workbook* came from — but does not close it: a phrasebook loaded
into a workbook of your own still reaches those verbs unprompted.

**Assessed and accepted, not fixed:** `SEC.12`, `SEC.14`, `SEC.16` and
`SEC.17`. Each needs a precondition an ordinary install does not meet —
mostly an Excel setting that ships off and that Frazaro never asks you to
turn on. The reasoning for each, and what would reopen it, is written down
rather than left implied.

The authoritative lists, kept current in one place instead of copied into
every release: [`README.md`](../README.md) in plain words, and
[`docs/BETA_REARVIEW.md`](BETA_REARVIEW.md) with the file, line, fix and
disposition for each.

Until these close: **load phrasebooks only from people you would accept a
macro-enabled workbook from — and treat a workbook someone sent you the
same way before you press Interpret.** Frazaro makes no network call and
does not update itself; check the README's *Known open security items*
when you return for a newer build. Vulnerability reports:
`docs/SECURITY.md`. Everything else: `docs/SUPPORT.md`.

## 0.5.2

### What changed

- **`SEC.1` — the `CallByName` reflection fallback removed from dynamic
  dispatch, built and owner-verified live.** Previously, any `.`-member
  name the interpreter didn't recognize natively fell through to VBA's
  own `CallByName`, reaching the real Excel object model with whatever
  name and arguments a phrasebook rule supplied — a heuristic, not a
  capability gate. A full-repo census found 25 members reached only
  through it, well beyond the G-TABLES surface this item's own design
  anticipated: plain cell `.value` reads, cross-sheet `.range` lookups,
  the `listobjects`/`listrows`/`listcolumns` chain, and several
  housekeeping macros. Each got its own fixed, audited native case before
  the fallback itself came out, so anything not on that list now refuses
  in words instead of reaching arbitrary late-bound dispatch. Two
  corrections found live, not assumed clean: a corpus-only first census
  missed `.value`/`.range` entirely (caught only because the host-test
  suite reads them, not the shipped phrasebook text), and a second pass
  then found every property already native for *writing* (`name`,
  `bold`, `size`, and 17 others) had never been native for *reading* —
  fixed by mirroring the write-side list into the read side in one pass
  rather than chasing each individually. `VLA_SELF-TESTS` pure 947/947,
  host 143/143; `VerifyReports` emitter 141/141, interpreter 141/141,
  both live in Excel. G-PIVOT never used this mechanism at all (it
  dispatches through dedicated runtime helpers); keyword-argument calls
  already had no fallback to begin with. Permissioned, declared
  capabilities with real external effect (`vlasendmail` today) are a
  separate, still-open item — see `SEC.7`. Full mechanism:
  `docs/BETA_REARVIEW.md`'s own SEC.1 entry.
- **`SEC.2` — `raw` behind explicit, per-phrasebook consent, built and
  owner-verified live.** A phrasebook using `raw` (literal VBA,
  previously unconsented) now shows a modal, naming the file, before it
  loads from disk; declining refuses the whole phrasebook, not just the
  `raw`-bearing rules. Two remembered scopes, an explicit choice rather
  than a silent default: *this workbook only* (safer — forging it needs
  write access to that one file) or *every workbook on this device*
  (more convenient, a wider target, named as such in the prompt
  itself). Gated at the file-path loader specifically, not the shared
  `EnglishLoadVocabularyText` primitive `VLA_Browser.bas`'s
  already-shipped host-free translate API calls directly and documents
  as never showing a dialog — an early draft got this wrong and only
  passed the purity ratchet on a technicality, caught before it
  shipped. No test-bypass toggle anywhere in the mechanism, by design.
  Full mechanism: `docs/BETA_REARVIEW.md`'s own SEC.2 entry.
- **`GO.6` — a working Load Phrasebook button, owner live-tested.**
  Found live while hand-verifying `SEC.2`: the only mechanism that
  technically loaded an external phrasebook (`VLA_IDE.IdeVocabPath`'s
  four candidate paths) was undocumented, built for internal
  edition/dev purposes, and REPLACED the base corpus by exact filename
  match rather than adding to it — no ribbon command existed for an
  org admin or community contributor to load their own. The new "Load
  Phrasebook" button calls `EnglishLoadVocabulary` directly, so it
  inherits `SEC.2`'s raw-consent gate and `G3`'s same-shape-collision
  refusal automatically, no second loading path. ADDS rather than
  replaces — `G3`'s existing cross-file override mechanism already
  resolves collisions between sources, `GO.1`'s ratified precedence,
  no interpreter change needed — persists per workbook (one
  `VLA_LoadedPhrasebooks` custom document property, an unbounded
  vbLf-joined list; no cap, the same as a source file's own import
  statements), and shows what's currently loaded after every load
  (`EnglishLoadedSourcesReport`). A moved or deleted remembered
  phrasebook is skipped with a note rather than blocking every other
  command; a genuine content collision still refuses, unchanged. Full
  mechanism: `docs/BETA_REARVIEW.md`'s own GO.6 entry.
- **The one `AS.1` gap closed: `paint cell {r:text}`.**
  `check_rule_coverage.ps1`'s first real report (after `GEXPANDERLINT.0`
  verticalized the phrasebook artifact) found a rule with zero
  test-success proofs. It had never worked: the rule called `vlacolr`
  (no "o"), a name that resolves nowhere in the shipped modules, and
  had no cell/range slot in its pattern at all, so it could never have
  painted a cell even with the spelling fixed. Corrected to the
  `set-fill-color` idiom every sibling color rule already uses
  (`pirate.vla`'s own "paint cell" rule confirmed the intended
  semantics) and given its missing test. 150/150 phrasebook rules now
  carry at least one proof.
- **`CO.4` — versions are now something Frazaro can compare, not just
  print.** Groundwork, with no button and nothing new to say yet: it is
  what a future phrasebook will be checked against when it declares a
  minimum version (`requires: version:0.5.1`), and what a generated
  module's own version stamp will mean once it carries one. The
  decision behind it is the substance. **The grammar's compatibility
  version is the release version you already see** — the one in Copy
  Feedback and in Add/Remove Programs — under the `MAJOR.MINOR.PATCH`
  rules this project already wrote down (`SD-14`). There is no second,
  separate "grammar version" to learn, and deliberately so: `PATCH` is
  *defined* as no observable change to what your existing sentences do,
  `MINOR` means something new became sayable, and `MAJOR` means a
  sentence that once shipped changed meaning or a program could behave
  differently after upgrading. Those rules already say everything a
  compatibility check needs, so inventing a parallel number would only
  create two things to keep in step. Scoping also corrected a
  long-standing internal misreading: `VLA_CORE_VERSION` looked like a
  grammar version and is not one — it, and 23 sibling constants, name
  the work item that last touched each module, and three modules
  legitimately share one value today. It is unchanged, and no
  compatibility check reads it. Ordering is plain numeric
  `MAJOR.MINOR.PATCH`, so `0.9.0` correctly sorts *before* `0.10.0`
  rather than after it the way plain text comparison would; a version
  that cannot be read (`banana`, or a `-beta` suffix, which this
  project has never used) is refused in words rather than being quietly
  treated as either satisfied or unmet, since both hide the typo.
- **`CO.6` — a written record of when each thing you can say became
  sayable.** New file, and unlike `CO.4` above this one is meant to be
  read: [`docs/GRAMMAR_SINCE.md`](GRAMMAR_SINCE.md) lists every phrasebook
  rule and every core form with the release it first **worked** in — 278
  entries, almost all of them `0.5.0`. It answers the question `CO.4`
  leaves open. Knowing that versions compare correctly does not tell you
  *which* version you need, and the version number alone is a loose
  answer: a release can go up because a ribbon button was added, which
  tells you nothing about whether a particular sentence will work. This
  file is the precise answer, and the thing a future `requires:`
  declaration will be checked against.

  **It records when a form first worked, not when it was first spelled** —
  a distinction with a real case in it. `paint cell` appears here at
  `0.5.2`, not `0.5.0`, even though the words shipped in `0.5.0`: as the
  `AS.1` entry above describes, that rule never once painted a cell. Dating
  it `0.5.0` would tell you a phrasebook using it runs on `0.5.0`, which is
  false. Entries are never edited afterwards, so a date that went in wrong
  would stay wrong — which is why the seed was checked against the actual
  release tags rather than taken from the generated phrasebook artifact.
  That check earned its keep: the artifact looked like it gained three
  rules in `0.5.1`, and it had not — those three were already sayable in
  `0.5.0` and the artifact had simply been stale, the same staleness the
  `0.5.1` notes below record fixing.

- **`F.10` — a phrasebook can now state what it needs, and is refused
  politely when it doesn't have it.** Write a line like
  `(requires-version "0.5.2")` at the top of a phrasebook and Frazaro
  checks it *before* loading anything from that file. If the build is too
  old you get a plain sentence — a phrasebook asking for `0.9.0` on this
  build is refused with "this phrasebook needs Frazaro 0.9.0 or newer;
  this is 0.5.2" — instead of rules that load and then mysteriously do
  the wrong thing. This is what
  [`docs/GRAMMAR_SINCE.md`](GRAMMAR_SINCE.md) above exists to be checked
  against: it tells a phrasebook author which version number to write.

  Nothing loads part-way. The check happens before the first rule is
  registered, so a phrasebook is either fully in or fully refused —
  and it does not matter where in the file the line sits.

  Two other kinds of requirement are understood and both currently
  **refuse**, on purpose rather than by omission.
  `(requires-capability "...")` is the permission system that is not
  built yet (`SEC.7`, below): since nothing can grant a capability, the
  honest answer to a phrasebook asking for one is no. `(requires-form
  "...")` — needing one specific sentence rather than a whole version —
  is understood but cannot be checked yet, because the record above
  lives in the source repository and is not carried inside Frazaro
  itself. A requirement Frazaro doesn't recognise at all is also
  refused: it cannot confirm the requirement is met, so it does not
  pretend to. Note this is a phrasebook *declaring* what it needs; it is
  not yet a restriction on what the verbs themselves may do — see the
  `SEC.7` item below, which is unchanged by this release.

  Because a version requirement is only as good as the record it is
  written against, the release checks now also refuse to let a form
  reach a release with no row in
  [`docs/GRAMMAR_SINCE.md`](GRAMMAR_SINCE.md). If you are writing a
  phrasebook, that means the version number you look up there covers
  every sentence Frazaro understands, not just the ones someone
  remembered to record.

### Known open security items

- **SEC.3** — generated code does not yet carry phrasebook provenance.
- **SEC.7** — a small set of verbs with real external effect (`vlasendmail`
  today) still runs with no permission check: a phrasebook you load can
  send mail with no consent prompt. `SEC.8` above narrows this but does
  not close it — it gates on where the *workbook* came from, not on what
  a phrasebook asked permission to do, so a phrasebook loaded into a
  workbook of your own still reaches these verbs unprompted.

`SEC.1`, `SEC.2` closed this release — see above.

Until these close: **load phrasebooks only from people you would accept a
macro-enabled workbook from.** Frazaro makes no network call and does not
update itself; check the README's *Known open security items* when you
return for a newer build. Vulnerability reports: `docs/SECURITY.md`.
Everything else: `docs/SUPPORT.md`.

## 0.5.1 — 2026-09-07

**Pre-flight for the corporate push.** The first release cut by
`tools/release.ps1` rather than by hand, and the day the static ratchets
went green again. Nothing here changes what a sentence means; every item
is the machinery that keeps the next four weeks honest.

### What changed

- **The static ratchets pass, and are now run on every push.** `0.5.0`
  shipped past a red `check_raise_ratchet.ps1` (five raw `Err.Raise` sites
  had accumulated since the ceilings were set) and a `check_id_registry.ps1`
  that misread four mid-sentence bold ids as duplicate definitions. The
  four genuinely raw refusals in `VLA_Relation`/`VLA_Sql` now carry
  catalogue ids (`relation-table-noncontiguous-areas`,
  `sql-internal-*`); the one re-raise with no id to carry is documented as
  the eighth site of `VLA`'s ceiling; the id registry counts a bold id as
  a definition only when no prose precedes it on its line.
- **Three ribbon buttons find the phrasebook again** (EDITION-VOCABPATH).
  *Translate to VLA / to VBA*, *Export Expanded Phrasebook* and *Phrasebook
  Test Coverage* had reported "vocabulary file on disk... none found" in
  the dev workbook since the phrasebook moved under `scripts/polyglotta/`.
  They now search that folder as a last candidate; Check/Compile's own
  embedded-chain loading is byte-for-byte unchanged.
- **The expanded-phrasebook staleness stamp ignores whitespace.** It was
  the source file's byte size, so a Lint VLA re-indent or a line-ending
  change made `check_rule_coverage.ps1` demand a re-export, and Beta's
  history holds four commits that changed nothing but that number. It is
  now a hash of the source's non-whitespace bytes, computed identically
  in VBA and PowerShell; only a token change counts as stale.
- **`scripts/english_expanded.vla` re-exported** against the current
  corpus, so `check_rule_coverage.ps1` reports on the phrasebook that
  actually ships. It now lives beside its source under `scripts/polyglotta/`.
- **`release.ps1` refuses the placeholder** release-notes section instead
  of publishing it.

### Known open security items

Unchanged from `0.5.0`, and still the first engineering item in the queue:

- **SEC.1** — dynamic dispatch is not yet capability-gated: a phrasebook you
  load can reach roughly what a macro in a workbook you open could reach.
- **SEC.2** — `raw` phrasebook rules (literal VBA) run without a consent
  prompt. Refused on the default Interpret path; executes only through
  Compile/Export, behind Excel's own VBA-project trust prompt.
- **SEC.3** — generated code does not yet carry phrasebook provenance.

Until these close: **load phrasebooks only from people you would accept a
macro-enabled workbook from.** Frazaro makes no network call and does not
update itself; check the README's *Known open security items* when you
return for a newer build. Vulnerability reports: `docs/SECURITY.md`.
Everything else: `docs/SUPPORT.md`.

## 0.5.0 — 2026-09-05

**A phrasebook for your workbook.** Frazaro lets people who are not
programmers automate Excel by writing English sentences that are *checked*
before they run, refuse with an explanation when they don't parse, and mean
exactly one thing when they do. This is a known-unfinished program, released
unfinished on purpose, because the only way to learn which sentences real
people reach for is to let real people reach for them. The open items are
counted, in order, in `docs/BETA_ROADMAP.md`.

### Download

| File | Choose this if |
|---|---|
| `Frazaro_English.xlam` | The universal default. An Office document, not a program: works wherever Excel does, including managed machines. |
| `Frazaro_Espanol.xlam` | The Spanish edition (bilingual: every English sentence still works). |

Register the add-in once from inside the product (**Register for auto-load**
on the Frazaro ribbon) or through Excel's Add-ins dialog. Removal is one
button, **Uninstall Frazaro**. Full instructions: `docs/DEPLOY.md`. The
Windows installer is not part of this release; it returns in the next one.

### What works, owner-verified

The full English → VLA → interpret/compile pipeline; the worksheet IDE
(Check / Run / Undo / Known Sentences); control flow, value actions,
lookups, list and range operations; the four-layer error model; `=SQL()`,
`=DATALOG()` and `=PROLOG()` worksheet functions over your own tables. All
under a golden-file, self-test and dual-backend-parity discipline.

### Honest limits

Windows desktop Excel is the platform; Mac runs the interpreted path but
cannot export VBA. Grammar coverage is growing weekly and is not yet
complete for any one profession's vocabulary. No external users yet: the
project is looking for its first pilot.

### Known open security items

Frazaro's own threat model (`docs/THREAT_MODEL.md`) is public, and three of
its findings are open in this release:

- **SEC.1** — dynamic dispatch is not yet capability-gated: a phrasebook you
  load can reach roughly what a macro in a workbook you open could reach.
- **SEC.2** — `raw` phrasebook rules (literal VBA) run without a consent
  prompt. Refused on the default Interpret path; executes only through
  Compile/Export, behind Excel's own VBA-project trust prompt. First item
  after this release.
- **SEC.3** — generated code does not yet carry phrasebook provenance.

Until these close: **load phrasebooks only from people you would accept a
macro-enabled workbook from.** The phrasebooks embedded in these downloads
are audited at build time. Frazaro makes no network call and does not update
itself; check the README's *Known open security items* when you return for
a newer build. Vulnerability reports: `docs/SECURITY.md`. Everything else:
`docs/SUPPORT.md`.

### Licence

Engine Apache-2.0; phrasebooks MPL-2.0 (a phrasebook you write in your own
file is yours); the one module Frazaro copies into your workbook is 0BSD;
everything Frazaro generates from your sentences is yours outright
(`OUTPUT-EXCEPTION.md`). No warranty: beta software, as-is. Take a backup
before you run a program you have not run before.
