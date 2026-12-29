# Frazaro Q & A; or, "On Looking Under the Hood"

> When someone says "I want a programming language in which I need only say what I wish done," give him a lollipop.

Alan J. Perlis, "Epigrams on Programming" (1982)

Frazaro is a small English that a spreadsheet can run. Below are thirty-eight questions about how it works, the plain ones first and the particular ones last. Each answer is brief and ends with where to read more. To use the page as a study guide, cover the answers and try the questions. The counts and the printed lines are those of release 0.15.0.

## I. The gist

*For everyone.*

### 1. What is Frazaro, in one breath?

A phrasebook for your workbook. You write the steps of a procedure as English sentences. Frazaro checks every sentence, refuses in words the ones it cannot read, and runs the rest inside Excel. It comes as an Excel add-in, a command line, and a web page, and a sentence means the same thing through each. The bet behind it: "A small, checked English is better than an unlimited, guessed one."

*Read more:* [What is Frazaro?](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#what-is-frazaro) · [The idea](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#the-idea) · [Level 0, the introduction](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/0-introduction.md)

### 2. Is it AI?

No. "There is no model and no statistics. Frazaro matches sentence shapes in a fixed order, so it can refuse but cannot guess." The two are not rivals, though. A model may draft your sentences, and the project has a line for the division of labor: "The model proposes. Frazaro decides. The person signs." And when what you want is a draft in your own words, "a prompt box is the right tool", which the comparison page says "without embarrassment".

*Read more:* [Questions people ask](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#questions-people-ask) · [What Frazaro is not](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/0-introduction.md#5-what-frazaro-is-not) · [An LLM's Guide to Frazaro](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/5-reference.md#r0-what-this-page-is) · [Frazaro beside Copilot, Office Scripts, and Python in Excel](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/COMPARISON.md)

### 3. Then did an AI write it?

It helped, and the README says so. Frazaro is built by "One developer, pair-programming with an AI assistant, under an unusually heavy testing discipline precisely because of that arrangement". So the tool that guesses was let into the workshop of the tool that does not, and the price of admission was the discipline: "a self-test suite, golden files, both backends run over the same programs, and build-time phrasebook audits." Question 37 asks who checks all that.

*Read more:* [Questions people ask](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#questions-people-ask) · [The lessons, each told as the bug that taught it](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/LESSONS.md)

### 4. So I need only say what I wish done?

No. Perlis's offer of a lollipop stands. You may say what the grammar has a sentence for: the structural sentences built into the engine, for deciding, repeating, and naming, and the rules of a phrasebook, of which the English one has 240. Any other sentence is refused in words, with the nearest shapes offered. That is the trade. You give up saying anything at all, and in return the text you read is the text that runs.

*Read more:* [What you can say](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#what-you-can-say) · [Every sentence shape in the phrasebook](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/5-reference.md#r7-every-sentence-shape-in-the-phrasebook)

### 5. What does a program look like?

Like the procedure you already wrote. This one lives in an ordinary document, between two tags:

```text
<Frazaro week="Week 39" (steps 1 and 2, automated by Accounts Payable)>

Work on sheet "Expenses".
Set receipted-total to sum of range D2:D26 where range E2:E26 matches "Yes".
Put "Reimbursement total, {week}" into cell H10.
Put receipted-total into cell I10.
Format cell I10 as dollars.
Make range H10:I10 bold.
Show "{week} reimbursement total: " joined with receipted-total.

</Frazaro>
```

The add-in reads only what stands between the tags, so a program can live inside the document that explains it. `week="Week 39"` is a value that the sentences use as `{week}`, and the parentheses hold a note for people.

*Read more:* [What is Frazaro?](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#what-is-frazaro) · [Lesson 19. Your SOP, as written](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/1-apprentice.md#lesson-19-your-sop-as-written)

### 6. May I say "please"?

Yes: `Please make the cell A1 bold.` is `Make cell A1 bold.` The words `the` and `please` are dropped everywhere, on the ground that "They can never be a reference." The words `a` and `an` are kept, and "passed over only where a grammar word is expected", because they can be one: "There is a column A." Courtesy is free. The indefinite article has a day job.

*Read more:* [Lesson 3. Anatomy of a sentence](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/1-apprentice.md#lesson-3-anatomy-of-a-sentence) · [Level 4, Words](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#4-words)

### 7. Why is it named in Esperanto?

*Frazaro* is Esperanto for *phrasebook*: "*frazo*, a phrase; *-ar-*, a collection of; *-o*, the ending of a noun." The project raises the objection to its own name before you can: "Esperanto was invented so that phrasebooks would be unnecessary. The project is named, in the language of the cure, after the symptom". The README takes the cheerful reading. English is only the first phrasebook, and "The name is the roadmap."

*Read more:* [Fifth objection: the name](https://github.com/Spreadsheet-Company/Frazaro/blob/main/DO_NOT_README.md#fifth-objection-the-name) · [Glossary](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/0-introduction.md#9-glossary)

### 8. Who owns what I make with it?

You do: "everything Frazaro generates from your sentences is yours outright". The engine is Apache-2.0, the phrasebooks are MPL-2.0 (one you write in your own file is yours), and the one module that Compile copies into your workbook is 0BSD. A compiled workbook "can be emailed, archived, or handed to a consultant with no licence obligation of any kind". The exception that says so keeps good company: it is "Modelled on the GCC Runtime Library Exception and the Bison exception, which exist for the same reason: a tool whose output contains fragments of the tool."

*Read more:* [License and status](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#license-and-status) · [The output exception](https://github.com/Spreadsheet-Company/Frazaro/blob/main/OUTPUT-EXCEPTION.md) · [What Compile puts into your workbook](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/DEPLOY.md#what-compile-puts-into-your-workbook)

## II. A sentence's journey

*For the person who owns a procedure.*

### 9. What happens between my sentence and my spreadsheet?

"Four things happen to a sentence, always in this order." It is loaded, it is validated, it is translated, and it is run.

```text
English   Put today into cell D1.
VLA       (set! (range "d1") (date))
VBA       range("d1") = date()
```

The middle line is VLA, the project's own small Lisp, and it is the one statement of what the sentence means. The step from English to VLA "is mechanical, like filling in a form. Nothing appears in the VLA that the sentence did not say."

*Read more:* [What happens to your sentences](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#what-happens-to-your-sentences) · [From sentence to spreadsheet](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/0-introduction.md#3-from-sentence-to-spreadsheet)

### 10. What happens when it does not understand me?

It says so, at that sentence, before anything has run:

```text
I understood 'put 1' - then I expected one of 'into'/'in' but found 'onto'.
```

A refusal has three parts: how far the reading got, what was expected and what was found, and up to three sentence shapes that begin the same way. Validation "stops at the first row it cannot read", so there is one thing to fix at a time. And no refusal sends you to the VBA editor. A check holds that "no message a Frazaro user can see tells them to use VBA".

*Read more:* [Lesson 18. Reading a refusal](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/1-apprentice.md#lesson-18-reading-a-refusal) · [R10. Refusals](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/5-reference.md#r10-refusals) · [The check](https://github.com/Spreadsheet-Company/Frazaro/blob/main/tools/check_no_vba_advice.ps1)

### 11. Why is it so strict about a comma?

Because the lenient rule is the dangerous one. A comma inside a number is read in one strict shape, a digit, a comma, and three digits: `1,000` is a thousand, and `1,00` is refused. The strictness is deliberate, "because the loose rule would read the typo `1,00` as `100`, and a silent magnitude error in a finance tool is the worst failure available". The lesson became a house rule: "when an ambiguity has a dangerous branch, resolve it loud, never silent."

*Read more:* [LESSONS.md, section III](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/LESSONS.md#iii-the-quoting-liberation-one-character-at-a-time) · [Loud on the dangerous branch](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#11-loud-on-the-dangerous-branch)

### 12. Interpret or Compile?

They are two ways to run one translation. **Interpret and Run** performs each sentence directly on the workbook and writes no code into your file: use it "Every day." **Compile and Run** writes the program out as a VBA module and runs that: use it "When an auditor wants the artefact, or a workbook has to run where Frazaro is not installed." Both are run over one body of programs and must leave the same sheets. The project's essay calls this "the first arrangement in the history of translation where both traitors are watched by a third party who cannot speak either language and only checks whether the two of them said the same thing."

*Read more:* [Lesson 21. Running for real](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/1-apprentice.md#lesson-21-running-for-real) · [Interpreter and compiler](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/3-master.md#16-interpreter-and-compiler) · [Second objection: translation](https://github.com/Spreadsheet-Company/Frazaro/blob/main/DO_NOT_README.md#second-objection-translation)

### 13. How does Undo take back what Excel's own Undo cannot?

By keeping copies. "Before a program's first sentence, Frazaro copies the sheets the program names and notes every tab's name, order and visibility." **Undo Last Run** puts the copies back. That restores state: it brings back a sheet the run deleted, "something Excel's own undo can't do", and it removes a sheet the run made. It is one run deep for each program, and it ends at the workbook's edge: "A file the program saved to disk, or an email draft it opened, is outside any sheet and stays as it is."

*Read more:* [What Undo covers](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/1-apprentice.md#what-undo-covers) · [What Undo covers (honestly)](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/DEPLOY.md#what-undo-covers-honestly)

### 14. What does a version number promise?

That your sentences still mean what they meant. The standing decision, `SD-4`, reads: "A sentence that has shipped keeps its spelling and its meaning, or is retired through a refusal that says what to write instead." The numbers follow from it: "**Patch**: nothing an existing sentence does has changed. **Minor**: something new can be said. **Major**: `SD-4` was invoked." A ledger records the release in which each sentence first worked. And `1.0.0` is spoken for: "It will be the release in which a named person outside the project runs their own procedure, on their own machine, with the author unreachable."

*Read more:* [Permanence](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#20-permanence) · [The grammar's since-ledger](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/GRAMMAR_SINCE.md) · [The release notes](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/RELEASES.md)

## III. The grammar

*For the person who keeps a team's vocabulary.*

### 15. What is a phrasebook?

A text file of rules, and the whole of the grammar: "The grammar is data." A rule is a pattern with typed holes, a template, and a proof:

```lisp
(english-vla
    "make cell {r:cell} {d:bold|italic}"
    (make-{d} (range {r})))
(test-success
    "Make cell A1 bold."
    (make-bold (range "a1")))
```

`{r:cell}` is a hole that must look like a cell. `{d:bold|italic}` accepts either word and carries it into the template. "A rule ships only with its proofs." The loader runs every proof each time a phrasebook loads, "and a phrasebook that fails its own proofs does not load." A phrasebook of your own layers on top of the English one.

*Read more:* [Phrasebooks: where the sentences come from](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#phrasebooks-where-the-sentences-come-from) · [Level 2, What a rule is](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/2-journeyman.md#1-what-a-rule-is) · [english.vla](https://github.com/Spreadsheet-Company/Frazaro/blob/main/scripts/polyglotta/english.vla)

### 16. How does the matcher choose among readings?

It does not choose. It takes the first. The contract is short enough to print whole:

> Rules are tried in registration order. Within a rule, items are matched left to right. A word must be that word. A hole consumes one token, one quoted string, one list, or one phrase of a built-in grammar. There is no lookahead and no backtracking inside a rule. The first rule that reaches the end of the sentence wins. There is no second reading.

To a logician this is "a Definite Clause Grammar with a cut after every clause, on purpose." If every rule fails, "the one that got furthest supplies the refusal". Hence the manual's line: "The teaching refusal of Level 1 is a consequence of the parser's poverty."

*Read more:* [A rule](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#6-a-rule) · [What was taken, and what declined](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#2-what-was-taken-and-what-declined) · [Decidability as a feature](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#8-decidability-as-a-feature)

### 17. English is ambiguous. What does Frazaro do about that?

It declines the invitation. In `Make cell A1 bold.`, the project's book of objections notes, "English has offered, in good faith, a sentence that could reasonably be asking a small prison to show some courage". Frazaro "resolves ambiguity the way a border does: not by understanding both sides but by admitting one." Two mechanisms do the admitting. The loader "expands every choice, every option and every spelling of every rule, and refuses a file in which two rules can present the same shape." And where rules of different shapes both fit a sentence, the earlier one wins: write "Specific before general", and "Your proof is what tells you" if you did not.

*Read more:* [First objection: a sentence has one meaning](https://github.com/Spreadsheet-Company/Frazaro/blob/main/DO_NOT_README.md#first-objection-a-sentence-has-one-meaning) · [Order and overlap](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/2-journeyman.md#11-order-and-overlap) · [Two kinds of ambiguity](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#9-two-kinds-of-ambiguity)

### 18. Why no parentheses, no `+`, and no pronouns?

Each was left out for the reader's sake. Type a `+` and you are told: "I don't understand the character '+' - write 'plus' for addition". An early version skipped the characters it did not know "and was quietly wrong. It now refuses, which is louder and better." Arithmetic has school's precedence and "**no parentheses**. A value too tangled to say in one breath is said in two sentences, with a name for the part", which is "how an auditor comes to find every intermediate figure named." And the logic sentences have no `X` and no `it`: "The **role noun** is the variable", so "there is no pronoun to resolve and nothing to resolve it wrongly."

*Read more:* [Lesson 3. Anatomy of a sentence](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/1-apprentice.md#lesson-3-anatomy-of-a-sentence) · [The built-in grammars](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#7-the-built-in-grammars) · [Nouns as variables](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#13-nouns-as-variables)

### 19. Can it speak pirate?

Aye, and Latin. A dialect is a phrasebook layered on the English one, and each of these arrives at the same form, `(set! (range "d1") (date))`:

```text
Pon hoy en la celda D1.              espanol.vla
Metu hodiau en la chelon D1.         esperanto.vla
Pone hodie in cellula D1.            latin.vla
Mark today upon the cell D1, savvy.  pirate.vla
```

Spanish ships as an edition of the add-in. The others are demonstrations, "proof of the seam rather than finished translations", and the project is candid about them: its essay of objections opens on the Latin phrasebook's `Fac cellulam A1 bold.`, "a sentence in Latin containing one English adjective it could not decline". In a clone of the repository, `frazaro prove distros\english` proves the base and seven dialects over it, and ends on `PASS 632/632`.

*Read more:* [Phrasebooks: where the sentences come from](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#phrasebooks-where-the-sentences-come-from) · [Another language](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/2-journeyman.md#15-another-language) · [pirate.vla](https://github.com/Spreadsheet-Company/Frazaro/blob/main/scripts/polyglotta/pirate.vla) · [latin.vla](https://github.com/Spreadsheet-Company/Frazaro/blob/main/scripts/polyglotta/latin.vla)

## IV. The middle language

*For developers, and the VBA-literate.*

### 20. Why is there a Lisp in my spreadsheet?

Because two ways of running need one statement of meaning. "If English went straight to VBA text, the interpreter would need its own second reading of English, and two readings means two meanings." So every sentence becomes a form of VLA, which the manual introduces as "VBA wearing parentheses: a 1:1 mapping, no semantic smoothing, no expression-if, no closures." The plainness is policy. From Lisp the project took "The middle language, and the habit of writing the language in itself", and declined "Closures, `gensym`, and being nicer than the host." A row that begins with `(` is accepted as VLA directly.

*Read more:* [Under the hood](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#under-the-hood) · [The bargain](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/3-master.md#1-the-bargain) · [What was taken, and what declined](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#2-what-was-taken-and-what-declined)

### 21. Are the macros hygienic?

No, on purpose. There is no `gensym`, and the rule in its place is "The caller names every binding." A swap is called as `(swap! left right holder)`, where the third word names the temporary, so that "An auditor who reads the VBA sees `holder`, which a person chose, and not `G__1047`." Expansion gives the same text every time, "byte for byte, which is what lets a test compare it", and "Collisions are loud." The limits are measured, too: nesting stops at 200 levels because "A first attempt raised it to 1,000 and the host ran out of stack somewhere between 150 and 250, so the number went back."

*Read more:* [No gensym](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/3-master.md#11-no-gensym) · [Where it stops](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/3-master.md#where-it-stops) · [prelude.vla](https://github.com/Spreadsheet-Company/Frazaro/blob/main/scripts/prelude.vla)

### 22. Can I trace a line of generated VBA back to my sentence?

Yes. Give the command line a program of two lines:

```text
Make cell A1 bold.
Put today into cell D1.
```

`frazaro translate-vba` prints, inside the procedure:

```vb
    range("a1").font.bold = True
    vla_step = 2 ' vla:9
    If vlatraceon() Then ' vla:10
        Call vlatracestep(2, vla_step_text(2)) ' vla:10
    End If
    range("d1") = date() ' vla:12 src:2
```

`src:2` is line 2 of your instructions, and `vla:12` is line 12 of the VLA in between. The step counter is how a stopped run "knows the sentence and the row", and every procedure ends in a handler, "so that a failure is reported in Frazaro's words and never in a VBA dialog with a Debug button." The first line shows a limit of the map: `make-bold` is a macro, and "A macro's own scaffolding carries no tags."

*Read more:* [Reading the VBA](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/3-master.md#17-reading-the-vba) · [The command line's reference](https://github.com/Spreadsheet-Company/Frazaro/blob/main/cli/README.md)

## V. The engines

*For people with questions about their tables.*

### 23. There is SQL in there?

And three more. The add-in carries four small languages as worksheet functions. `=SQL()` asks which rows, `=DATALOG()` what follows, `=PROLOG()` what can be shown, and `=OPTIMIZE()` which choice breaks no rule. A question can also be a sentence:

```text
Show everyone who reports to "Alice" directly or not in Reports as team in cell E2.
```

That sentence writes a live `=DATALOG(...)` formula into E2, so the answer follows the table. `=SQL()` is "a frozen, SQLite-leaning subset" that refuses by name what it leaves out, outer joins among them. `=OPTIMIZE()` is "the newest and is partly built", and it too refuses by name what it does not yet do.

*Read more:* [Asking questions of your tables](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#asking-questions-of-your-tables) · [Four languages](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#17-four-languages) · [Lesson 20. Questions of your tables](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/1-apprentice.md#lesson-20-questions-of-your-tables)

### 24. Why keep Datalog when Prolog can say everything it can?

Because "everything" includes programs that never end. "Datalog is Prolog with things removed, and each removal is a guarantee." Remove function symbols, and "The answer is finite. Evaluation terminates." So "Every question written as a sentence goes to DATALOG", and a person whose organization chart contains a loop by mistake still "gets an answer. Under Prolog the same person would get a ceiling and a refusal, and would be right to feel that the fault was not theirs." The section's own summary: "Restriction is the feature, checked when the rules load and not discovered while they run."

*Read more:* [Restriction as the feature](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#18-restriction-as-the-feature)

### 25. How do you promise that a search will stop?

By counting work. `=PROLOG()` has ceilings "on depth, on list length and on work, and refuses by name when one is reached." The list ceiling is 1,000, and the source says why: "it exists because of a measurement, not a worry." A chain of 5,000 dropped cleanly, one of 8,000 ran VBA out of stack, and the ceiling sits well under both. Datalog's one way to run on, a rule that counts upward without end, "meets a ceiling of 10,000 rounds and is refused". `=OPTIMIZE()` takes its effort as "Work, never seconds", though a formula in a cell also answers to a ten-second guard, which says so when it trips.

*Read more:* [Four languages](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#17-four-languages) · [The ceilings in the source](https://github.com/Spreadsheet-Company/Frazaro/blob/main/src/VLA_Prolog.bas) · [OPTIMIZATION.md](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/OPTIMIZATION.md)

## VI. The second implementation

*For developers, including the ones without Excel.*

### 26. Why is there a second implementation, in Rust?

So that the language can leave Excel. The add-in is VBA and runs only there. The Rust is the same language in three crates: `vla-lang`, the language itself, with "No English, no file format, no clock, and no dependency"; `frazaro-core`, the English, the VBA, and the workbooks, whose one dependency is `vla-lang`; and `frazaro`, the command line. `cargo install frazaro` downloads the project's own crates "and nothing from anyone else." The same core compiled to WebAssembly is the web page, "one HTML file that runs from disk".

*Read more:* [The command-line door and the web page](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#the-command-line-door-and-the-web-page) · [vla-lang](https://github.com/Spreadsheet-Company/Frazaro/blob/main/vla-lang/README.md) · [frazaro-core](https://github.com/Spreadsheet-Company/Frazaro/blob/main/core/README.md) · [frazaro on crates.io](https://crates.io/crates/frazaro)

### 27. When the two implementations disagree, which one is right?

The VBA, by treaty. "The VBA in `src/` is the reference implementation (`SD-18`: a second-host engine follows the goldens, never leads them). It cannot run outside Excel, so it does not run in CI and never will. It testifies through the goldens it produced". The Rust is scored against those files: `31 passed, 0 failed, 2 not attempted, 1 library` at 0.15.0. The scorer is examined before it is believed: its control run "first proves the runner on a fake door and a mutant." And the treaty provides for the succession, a day on which "the reference changes hands", by "a dated amendment to `SD-18`, written by the owner, never inferred by a script."

*Read more:* [The reference, and how it testifies](https://github.com/Spreadsheet-Company/Frazaro/blob/main/conformance/README.md#the-reference-and-how-it-testifies) · [For contributors](https://github.com/Spreadsheet-Company/Frazaro/blob/main/cli/README.md#for-contributors) · [The VBA behaviors a port must match](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/INTRINSICS.md)

### 28. What does `frazaro build` write, and why the same bytes on every machine?

A workbook, from sentences, with no Excel on the machine. It writes only "what a sheet can hold with nothing running": values and formulas, each formula with the value it computes. The seven sentences in the command line's README build to this anywhere:

```text
wrote hello.xlsx: 10972 bytes, sha256 F0FF6C09A57D9E82D0D24E46102FD8572039F631A37A7534B5D153582874AFA0
```

The bytes repeat because the writer leaves out whatever varies: "a fixed part order, stored entries stamped 1980-01-01, no author and no date". Then `frazaro rebuild hello.xlsx` reads the sentences back out of the workbook, builds again, and answers `This workbook was built from these 7 sentences by Frazaro 0.15.0: yes.` Save the file from Excel and the answer becomes a refusal, "because Excel rewrites every part on save, by design."

*Read more:* [Five minutes](https://github.com/Spreadsheet-Company/Frazaro/blob/main/cli/README.md#five-minutes) · [frazaro build](https://github.com/Spreadsheet-Company/Frazaro/blob/main/cli/README.md#frazaro-build) · [The core's contract](https://github.com/Spreadsheet-Company/Frazaro/blob/main/core/README.md#the-contract)

### 29. Can it read a workbook it did not write?

Yes, an `.xlsx` or an `.ods`, from the file, with no Excel on the machine. `frazaro reflect` prints a workbook as relations, one to a line: its sheets, names, Tables, cells, formulas, and what each formula refers to. `frazaro diff` says what changed between two workbooks. `frazaro audit` lists where the risks are: constants typed over a column of formulas, formulas inconsistent with their neighbors, names nothing refers to, references to empty cells, hidden sheets, and links to other workbooks. All three "read and never write".

*Read more:* [frazaro reflect](https://github.com/Spreadsheet-Company/Frazaro/blob/main/cli/README.md#frazaro-reflect) · [frazaro diff](https://github.com/Spreadsheet-Company/Frazaro/blob/main/cli/README.md#frazaro-diff) · [frazaro audit](https://github.com/Spreadsheet-Company/Frazaro/blob/main/cli/README.md#frazaro-audit)

## VII. Trust

*For the reviewer in IT.*

### 30. What can a hostile phrasebook or workbook do?

What a macro can, if you let it in, and the README says so in bold: "load phrasebooks only from people you would accept a macro-enabled workbook from". The gates stand further in. A rule that carries literal VBA is marked `raw` and "triggers a consent dialog naming the file before it loads". The interpreter reaches "only a fixed, named list of object-model members and refuses anything else in words". A formula that could carry data out, such as a `WEBSERVICE` call, is "Refused by name before anything is written". And under Interpret, a program in a workbook from the internet may not reach outside it; Frazaro has no button to allow that, "so that a workbook arriving from outside cannot carry its own permission slip." Compile is not gated this way, and the summary for IT reviewers says so. The items still open are in the README, by ID.

*Read more:* [Known open security items](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#known-open-security-items) · [The threat model](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/THREAT_MODEL.md) · [The summary for IT reviewers](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/IT_REVIEW.md)

### 31. How can a program prove that it does not phone home?

By having nothing to phone with. The web page's engine is a WebAssembly module that "imports nothing", and a module with no imports has no way to reach a network, a file, or a clock; a check reads the fact "off the built module". The crates' contract is "Bytes in, bytes out, nothing else." The add-in is held by a scan of its source: "It has no HTTP client, socket or download API", and "no update check and no telemetry, by standing decision (SD-13)." What your own program may reach, a file it saves or an email draft it leaves for you to send, is listed in the same review.

*Read more:* [What it can reach](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/IT_REVIEW.md#3-what-it-can-reach) · [What the web page promises](https://github.com/Spreadsheet-Company/Frazaro/blob/main/web/README.md#what-it-promises) · [The check](https://github.com/Spreadsheet-Company/Frazaro/blob/main/tools/check_core_imports.ps1)

## VIII. The recalculation engine

*For language designers, and for anyone a floating-point number has ever bitten.*

### 32. The design said the core would hold no calc engine. What happened?

It did say so, under "What the core does not contain, on purpose": "A calc engine: formulas go to the host". Then a design sitting amended the sentence in writing, with its date: "Values come from a recalculation engine over a declared subset." What survived the change of mind is the manner. The subset "is chosen by measurement, not taste: in the Enron corpus, 76% of spreadsheets use the same 15 functions". And a formula outside the subset is never guessed at. It shows `(not-computed "LARGE")`, with the function named, and a cell that reads it "inherits the label". "Nothing is ever claimed that was not computed."

*Read more:* [The horizon](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/HORIZON.md) · [The shape, and the decisions](https://github.com/Spreadsheet-Company/Frazaro/blob/main/web/CALLOSUM.md#7-the-shape-and-the-decisions) · [frazaro calc](https://github.com/Spreadsheet-Company/Frazaro/blob/main/cli/README.md#frazaro-calc)

### 33. How do you know that your SUM is Excel's SUM?

By asking Excel, through its files. A workbook that Excel saved holds, beside each formula, the value Excel computed, and those values are the oracle: "the cached values Excel saved". `frazaro calc` computes every formula again and prints both values with a verdict:

```text
(calc "Output" "C2" "=B2+B3" 15 15 agree)
```

The verdicts are `agree`, `differ`, and `unchecked`, the last for a formula with nothing to compare. Two numbers agree "to fifteen significant digits, the precision Excel documents for its arithmetic".

*Read more:* [frazaro calc](https://github.com/Spreadsheet-Company/Frazaro/blob/main/cli/README.md#frazaro-calc) · [The treaty's oracles](https://github.com/Spreadsheet-Company/Frazaro/blob/main/conformance/README.md#the-oracles)

### 34. Does 0.1 + 0.2 equal 0.3?

In a spreadsheet it does, and so it does here. Build a workbook from `Put formula "=0.1+0.2=0.3" into cell A1.` and `Put formula "=0.1+0.2" into cell A2.`, and ask `frazaro calc` for them back:

```text
(calc "Output" "A1" "=0.1+0.2=0.3" true true agree)
(calc "Output" "A2" "=0.1+0.2" 0.30000000000000004 0.30000000000000004 agree)
```

The sum is the same double it is everywhere. The comparison is Excel's, which holds "two numbers equal to fifteen significant digits equal". The kindness ends where Excel's does: "a lookup matches a number exactly". (Both columns here are Frazaro's own, since Frazaro built the file. The verdict earns its keep on a file that Excel saved.)

*Read more:* [frazaro calc](https://github.com/Spreadsheet-Company/Frazaro/blob/main/cli/README.md#frazaro-calc)

### 35. Does Frazaro believe in 29 February 1900?

It keeps the day, which is not the same as believing in it. In the treaty's words, "1 is 1 January 1900, 60 the 29 February 1900 that never was, which Excel keeps". The source adds one possessive, "Lotus's", for the older spreadsheet that first counted the day. Build `=DATE(1900,2,29)` and `=DAY(60)` as in the last question, and:

```text
(calc "Output" "A1" "=DATE(1900,2,29)" 60 60 agree)
(calc "Output" "A2" "=DAY(60)" 29 29 agree)
```

The phantom day has a consequence, recorded in the source: "Serial 1 is a Sunday, which the true 1 January 1900 was not: Excel counts weekdays by its serials."

*Read more:* [The treaty on the date functions](https://github.com/Spreadsheet-Company/Frazaro/blob/main/conformance/README.md#amendment-of-2026-10-20-oracle-12s-date-functions-kernel8-its-fourth-slice) · [dates.rs](https://github.com/Spreadsheet-Company/Frazaro/blob/main/vla-lang/src/calc/dates.rs)

### 36. What is "the machine", and why does every sheet have a twin?

"`machine::Machine` is a grid kept between calls, for a game engine that steps it at a frame rate", through four calls: load, write, step, and view. A spreadsheet has no yesterday, so the machine supplies one. At the end of each frame it "copies every sheet's values into its twin, `X.last`, a hidden sheet the next frame's formulas read the previous frame from". Conway's Life is then one rule filled over `B2:LG199`, in which `Screen.last!A1:C3` means "my eight neighbors and me, last frame". That is "62,964 formulas", and a frame of them steps "in about 2.3 ms natively on the repository's bench machine". The game engine that stands on the machine is a sister project, [Alonzo](https://github.com/Spreadsheet-Company/Alonzo).

*Read more:* [vla-lang, What it does](https://github.com/Spreadsheet-Company/Frazaro/blob/main/vla-lang/README.md#what-it-does) · [The place a verb writes](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/3-master.md#the-place-a-verb-writes) · [The shape, and the decisions](https://github.com/Spreadsheet-Company/Frazaro/blob/main/web/CALLOSUM.md#7-the-shape-and-the-decisions)

## IX. The long view

*For skeptics.*

### 37. Who checks the checker?

Another checker, and at the end a person. The evidence comes in layers, and the manual says what each one cannot show. Golden files: "A golden detects change, not error." Answers written down by the engine's own authors: "Two readings by one author converge on consistency, which is not the same as truth." So some answers also go to a solver "from another tradition entirely", which "Frazaro never runs"; a person does. The manual opens on the remark that a language is a dialect with an army and a navy, and closes by counting its own forces: "It has a register of standing decisions and thirty check scripts. Opinions differ on whether that is a navy." The count has since doubled. The question stands.

*Read more:* [Proofs about the prover](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/4-wizard.md#19-proofs-about-the-prover) · [The testing checklist](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/TESTING.md) · [The checks themselves](https://github.com/Spreadsheet-Company/Frazaro/tree/main/tools)

### 38. Where is it going?

Toward the file, and away from any single host. The horizon document marks every idea as **math exists**, **engineering**, or **fiction**, on the ground that "An idea with no mark is a vibe, and the file does not keep vibes." Its phrase for the role: "Neither tenant nor competitor: **compiler.** A compiler has targets, not landlords." Its phrase for the ambition: "The SQL of spreadsheets: a sentence language that any spreadsheet can run, that proves every sentence, and that the reader never has to install." The nearer goal is question 14's, and the README gives it a weekday: "on a Monday, with the owner unreachable."

*Read more:* [The horizon](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/HORIZON.md) · [The road to it](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/SINGULARITY.md) · [The roadmap](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/BETA_ROADMAP.md)

## Where to start

Three doors, one language. The web page, [frazaro.spreadsheet.company](https://frazaro.spreadsheet.company), needs nothing installed. The command line is `cargo install frazaro`. The add-in is two minutes from the [README](https://github.com/Spreadsheet-Company/Frazaro/blob/main/README.md#try-it-in-two-minutes). Then come the six levels of the [tutorial](https://github.com/Spreadsheet-Company/Frazaro/blob/main/docs/tutorial/0-introduction.md#7-the-six-levels), numbered 0, 1, 2, 3, 4, and `0b101`, "which is five, written the way its intended reader counts." And when a sentence you reach for is refused, send it in: "misunderstood sentences are exactly how the language learns new ones."
