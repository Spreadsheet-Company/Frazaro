//! frazaro: the command-line door to frazaro-core.
//!
//! The commands this door will carry, in the order the slices of
//! docs/HORIZON.md section 12 deliver them: compile (PORT.5), check,
//! build, run, ask, diff, rebuild, prove. The door reads the files; the
//! core sees text and gives text back. The conformance contract is
//! conformance/README.md: an oracle this version does not attempt exits 3,
//! a refusal writes its words to stderr and exits 1.

use std::io::Write;
use std::process::ExitCode;

use frazaro_core::reflect::{print, ArrayKind, Record, Row, Sink, Value};

mod git;
mod phrasebook;
mod phrasebook_diff;

const USAGE: &str = "\
frazaro - a compiler from sentences to spreadsheets

usage:
  frazaro compile <program.vla> [--prelude <prelude.vla>]
                         the VBA of a VLA program, to stdout (PORT.5)
  frazaro load <phrasebook.vla> [--prelude <prelude.vla>] [--allow-raw]
                         load a phrasebook, its proofs run as the add-in
                         runs them, and report what it holds, the line
                         EnglishVocabStats prints (PORT.6, slice 6c);
                         --allow-raw is the consent a (raw ...) form needs
  frazaro prove <phrasebook.vla|folder> [--prelude <prelude.vla>] [--allow-raw]
                         the treaty's oracle 3: every proof run, each
                         failure printed, then PASS n/n or FAIL k/n (k of
                         n passed), exit 0 or 1 (PORT.6, slice 6d); the
                         prelude is prelude.vla beside the file or in its
                         parent folder, else the one inside frazaro, unless
                         --prelude names one; an engine proof file exits 3
                         (not attempted, PORT.9); a folder holding
                         distro.vla is a distro (KERNEL.2), proved whole:
                         its base phrasebook alone, then its overlay and
                         each dialect over the base, as the doors load
                         them, one line a book, a library listed and not
                         scored, the manifest's prelude unless --prelude
                         names one, and the total last
  frazaro audit-phrasebook <phrasebook.vla> [<phrasebook.vla> ...] [--prelude <prelude.vla>] [--allow-raw]
  frazaro audit-phrasebook <folder> [--prelude <prelude.vla>] [--allow-raw]
                         the phrasebook audit (F.4), the first gate of the
                         add-in's build: the phrasebooks load in the order
                         given, every proof run, and each defect no proof
                         shows is a line after AUDIT: - a rule whose every
                         sentence an earlier rule reads, a word of a rule
                         that the expression before it would take, a word
                         dropped before a slot - then CLEAN or DEFECTS n,
                         exit 0 or 1; english.vla with no such file beside
                         the caller is the one inside frazaro, so a
                         phrasebook of your own is audited over it as
                         english.vla phrasebook.vla; a folder holding
                         distro.vla is a distro, each book audited as prove
                         proves it, one line a book, and the total last
  frazaro diff-phrasebook <old.vla> <new.vla> [--over <base.vla> ...] [--old-over <base.vla> ...] [--prelude <prelude.vla>] [--old-prelude <prelude.vla>] [--allow-raw] [--counts] [--kept]
  frazaro diff-phrasebook <new.vla> [--over <base.vla> ...] [--prelude <prelude.vla>] [--allow-raw] [--counts] [--kept]
  frazaro diff-phrasebook <new.vla> --readings <old_readings.txt> [--over <base.vla> ...] [--prelude <prelude.vla>] [--allow-raw] [--counts] [--kept]
                         what changed in a phrasebook: both load, each over
                         the books --over names, and every sentence either
                         can be asked is read by both - each shape of each
                         rule made a sentence, and each proof's - a
                         sentence read differently one row, the sentence
                         and its two sides: (changed ...) where both read
                         it and write otherwise, (lost ...) where the
                         second refuses it, (moved ...) where another rule
                         writes the same and the first rule still stands,
                         (gained ...) where the second reads what the
                         first refused; with one phrasebook, what it adds
                         to the books it stands over and takes from them;
                         english.vla with no such file beside the caller
                         is the one inside frazaro; a failing proof is a
                         note and stops nothing; with --counts, the counts
                         and times alone; exit 0 whenever it ran; with
                         --kept, exit 1 where a sentence is changed or
                         lost, which is how a release is held to the one
                         before it; --old-over and --old-prelude name what
                         the older phrasebook stood over and under, where
                         that is not the newer one's; with --readings, the
                         older side is a file of readings written when it
                         was current, a row a sentence, (asked ...), and
                         only its sentences are asked
  frazaro translate-vla <program.txt> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] [--allow-raw]
                         the treaty's oracle 1: the program's VLA, the text
                         EnglishToVla writes, to stdout (PORT.6, slice 6e);
                         each phrasebook loads in order, its proofs run
  frazaro translate-vba <program.txt> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] [--allow-raw]
                         oracle 1a: that VLA compiled, the VBA the add-in
                         would write (EnglishToVba)
  frazaro build <program.txt> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] --out <file.xlsx> [--into <model.xlsx>] [--replace] [--allow-raw]
                         the writer (PORT.7): the program translated as
                         translate-vla translates it, then written as a
                         workbook: the Frazaro sheet holds the sentences in
                         column B with OK beside each in column C, as the
                         add-in's Check marks them (slice 7a), and the sheets
                         the sentences describe hold what a sheet can hold
                         with nothing running - values and formulas into
                         cells, on the sheet the program names (slice 7b); a
                         sentence that needs the add-in's Run is refused by
                         name, and a file already at --out is refused unless
                         --replace is given; the workbook carries its build
                         stamp, the defined name Frazaro.Build (slice 7c);
                         with --into, the sheets are added to that workbook,
                         whose own parts are copied byte for byte and never
                         written to by a sentence (slice 7d)
  frazaro rebuild <file.xlsx> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] [--allow-raw]
                         the sentences read back out of a built workbook's
                         Frazaro sheet, its stamp checked against them and
                         the files given, the build done again and compared
                         whole: one line, yes (exit 0) or no with why (exit
                         1); a file that is not a build is refused (slice 7c)
  frazaro reflect <file.xlsx|.ods> [--looks] [--git] [--counts] [--functions] [--cone <Sheet!A1> ...]
                         the reader (PORT.8, slices 8a and 8b; an
                         OpenDocument .ods file reads the same from slice
                         8e, its formulas spelled as the formula bar shows
                         them): the workbook's relations to stdout in a
                         fixed order,
                         one form a line - every sheet with its state, every
                         name, every Table, then sheet by sheet each cell's
                         value as the file holds it, each formula's text as
                         the formula bar shows it, and what the formula
                         refers to, one row per distinct reference; with
                         --counts, counts and times alone, one line a sheet
                         by position and one for the workbook, the distinct
                         formulas in R1C1 and the INDIRECT and OFFSET calls
                         among them, so that nothing confidential leaves the
                         machine; with --cone, a cell's cone sized through
                         names and Tables and across sheets, counts alone,
                         and where it is blind; with --functions, one row
                         per function the formulas call with the number of
                         cells calling it, most called first, counts alone
                         (KERNEL.6's instrument); with --looks (KERNEL.57),
                         the workbook as the record prints each sheet whole,
                         so that it loads as a cartridge's rows: each
                         sheet's gridlines, the columns and rows of its
                         extent that have settings and the formats its cells
                         use before its cells, a formula's saved value as a
                         value row after it, a date as its serial, each
                         cell's style row after its rows, and a workbook's
                         conditional formats as rows of their own, each with
                         the format it names; what the record
                         cannot hold is left out and said on stderr, and
                         --looks --counts counts it (an .ods file's looks
                         read from its styles, its data styles and its
                         settings, as a package's); with --git (PORT.19), as
                         git's text conversion wants them: each row one line
                         whatever its text holds, a file that does not read
                         a row that says so, exit 0; a file that is not a
                         workbook, a part with a DOCTYPE, or a shape this
                         version does not read is refused by name
  frazaro diff <old.xlsx|.ods> <new.xlsx|.ods> [--by-address] [--counts]
  frazaro diff [--by-address] --git <git's own arguments>
                         the difference between two workbooks (PORT.8, slice
                         8c), read as reflect reads them: the sheets in one
                         file alone, then the names and Tables that differ,
                         then on each matched sheet the rows and columns
                         removed and added, and cell by cell what changed,
                         old and new side by side - a value, a formula with
                         its cached value, or blank - one form a line in a
                         fixed order, nothing when the two hold the same;
                         what only moved with a row or a column is no change
                         (PORT.19), and --by-address compares each cell with
                         the one at its own address instead; with --counts,
                         the counts and times alone; with --git, the last
                         word of git's setting diff.<name>.command, the same
                         rows for git: the file and the ids of its two
                         versions first, a file that does not read a row
                         that says so, each row one line, exit 0
  frazaro audit <file.xlsx|.ods> [--counts]
                         the audit list (PORT.8, slice 8d): where a
                         workbook's risks are, read from the file - a
                         constant typed over a column of formulas, a formula
                         inconsistent with its neighbours, a name nothing
                         refers to, a reference to an empty cell, a hidden
                         sheet, a link to another workbook - one finding a
                         line in a fixed order, nothing when there is
                         nothing to report; with --counts, the six counts
                         and the times alone
  frazaro calc <file.xlsx|.ods> [--counts | --shapes]
                         recalculation (KERNEL.7): the workbook read as
                         reflect reads it into the grid, every formula
                         computed in dependency order under the declared
                         subset, and one row per formula cell and per cell
                         of a block a legacy array formula fills, its
                         formula the block's - the sheet,
                         the cell, the formula, the computed value, the
                         value the host saved, and agree, differ or
                         unchecked - sheet by sheet in row order, every
                         cycle named first by its cells; a function this
                         version does not compute shows not computed here
                         with its name, and a cell that reads it inherits
                         the label; with --counts, the counts and times
                         alone; with --shapes, nothing computed and the
                         plan an engine's machine makes of the grid printed,
                         its census (KERNEL.30): a plan row of totals, a
                         readers row a sheet and a shape row a formula
                         shape - its cells, the levels it spans, its runs
                         and the path each of its reads takes; exit 0
                         whenever the calculation or the plan ran
                         the view record (KERNEL.4): the program translated
                         and built as build builds it, into the sheet model
                         alone with nothing written, and one window of one
                         sheet printed as the lines a viewport draws from -
                         every sheet, the window, the sheet's extent and
                         gridlines, the window's columns and formats, then
                         cell by cell in row order the value or the formula
                         as reflect spells it, each formula followed by its
                         computed value (KERNEL.7) or not computed here with
                         the function named, the cell's format and the row
                         of the sentence that wrote it; without --window,
                         the sheet's whole extent; a sheet the program does
                         not make, or a window that is not a rectangle of
                         cells, is refused by name
  frazaro version        the version of the core this door is built on
  frazaro help           this text

Without --prelude a command uses the prelude inside frazaro, and without
--phrasebook its english.vla: the repository's scripts/prelude.vla and
scripts/polyglotta/english.vla, byte for byte, so that an installed frazaro
needs no file beside it. --phrasebook names the whole list, in order, as
the add-in loads them, english.vla first; `--phrasebook english.vla` with
no such file beside you is the one inside frazaro.

Not in this version (docs/HORIZON.md, section 12, slice by slice):
  check, run, ask
";

/// A file as text: UTF-8, a leading byte-order mark dropped, line endings
/// as they are on disk (the core and the reference both leave them alone).
fn read_text(path: &str) -> Result<String, String> {
    let bytes = std::fs::read(path).map_err(|e| format!("cannot read {path}: {e}"))?;
    let bytes = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(&bytes);
    String::from_utf8(bytes.to_vec()).map_err(|_| format!("{path} is not valid UTF-8"))
}

/// A file a command needs but cannot find: the catalogue's refusal for that
/// kind of file (the reference's `english-program-file-not-found` and
/// `english-vocab-file-not-found`; a VLA source and the prelude take
/// VLA.bas's two), to stderr with exit 1, as any refusal.
fn refuse_missing(id: &str, path: &str) -> ExitCode {
    eprintln!("{}", frazaro_core::messages::raise(id, &[("path", path)]));
    ExitCode::from(1)
}

fn is_file(path: &str) -> bool {
    std::path::Path::new(path).is_file()
}

fn option_after<'a>(args: &'a [String], name: &str) -> Option<&'a str> {
    args.iter()
        .position(|a| a == name)
        .and_then(|i| args.get(i + 1))
        .map(String::as_str)
}

/// The prelude and the English phrasebook inside the door, byte for byte the
/// repository's scripts/prelude.vla and scripts/polyglotta/english.vla
/// (tools/check_crate_data.ps1 holds the copies under cli/data/ to them):
/// what a command uses when --prelude or --phrasebook is not given, so that
/// an installed frazaro needs no file beside it.
const BUILT_IN_PRELUDE: &str = include_str!("../data/prelude.vla");
const BUILT_IN_ENGLISH: &str = include_str!("../data/english.vla");
/// The name the built-in phrasebook loads under, which a refusal shows.
const BUILT_IN_ENGLISH_NAME: &str = "english.vla (inside frazaro)";

/// The prelude a command works with: the file --prelude names, read and
/// checked, or the one inside the door; the exit code to end the command
/// with comes back as the error.
fn prelude_of(args: &[String]) -> Result<String, ExitCode> {
    match option_after(args, "--prelude") {
        Some(path) => {
            if !is_file(path) {
                return Err(refuse_missing("vla-file-not-found", path));
            }
            read_text(path).map_err(|e| {
                eprintln!("frazaro: {e}");
                ExitCode::from(2)
            })
        }
        None => Ok(BUILT_IN_PRELUDE.to_string()),
    }
}

/// A phrasebook holds a `<lingua>-vla` rule or a proof form at the top
/// level; the same lexical rule tools/prove.ps1 inventories by (a file with
/// neither is a library, or an engine proof file).
fn is_phrasebook_text(text: &str) -> bool {
    text.lines().any(|l| {
        if l.starts_with("(test-success") || l.starts_with("(test-fail") {
            return true;
        }
        let Some(rest) = l.strip_prefix('(') else {
            return false;
        };
        let head: String = rest
            .chars()
            .take_while(|c| !c.is_whitespace() && *c != '(' && *c != ')')
            .collect();
        head.ends_with("-vla") || head.ends_with("-vla-override")
    })
}

/// `prelude.vla` beside a file, or in its parent folder, as a path string.
fn prelude_beside(file: &str) -> Option<String> {
    let dir = std::path::Path::new(file)
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .map(std::path::Path::to_path_buf)
        .unwrap_or_else(|| std::path::PathBuf::from("."));
    for candidate in [dir.join("prelude.vla"), dir.join("..").join("prelude.vla")] {
        if candidate.is_file() {
            return Some(candidate.to_string_lossy().into_owned());
        }
    }
    None
}

fn compile(args: &[String]) -> ExitCode {
    let Some(program) = args.first() else {
        eprintln!("usage: frazaro compile <program.vla> [--prelude <prelude.vla>]");
        return ExitCode::from(2);
    };
    if !is_file(program) {
        return refuse_missing("vla-source-not-found", program);
    }
    let prelude = match prelude_of(args) {
        Ok(p) => p,
        Err(code) => return code,
    };
    let source = match read_text(program) {
        Ok(s) => s,
        Err(e) => {
            eprintln!("frazaro: {e}");
            return ExitCode::from(2);
        }
    };
    match frazaro_core::emit::compile(&source, &prelude) {
        Ok(vba) => {
            use std::io::Write;
            let mut out = std::io::stdout().lock();
            if out
                .write_all(vba.as_bytes())
                .and_then(|_| out.flush())
                .is_err()
            {
                return ExitCode::from(2);
            }
            ExitCode::SUCCESS
        }
        Err(refusal) => {
            eprintln!("{refusal}");
            ExitCode::from(1)
        }
    }
}

/// `frazaro load`: a phrasebook through the core's loader, with the two
/// gates the reference's file loader runs and its text loader leaves to
/// the door: a required capability (none can be granted yet), and SEC.2's
/// consent for a `(raw ...)` form, which the person gives with --allow-raw.
fn load(args: &[String]) -> ExitCode {
    let Some(book) = args.first() else {
        eprintln!("usage: frazaro load <phrasebook.vla> [--prelude <prelude.vla>] [--allow-raw]");
        return ExitCode::from(2);
    };
    let allow_raw = args.iter().any(|a| a == "--allow-raw");
    if !is_file(book) {
        return refuse_missing("english-vocab-file-not-found", book);
    }
    let prelude = match prelude_of(args) {
        Ok(p) => p,
        Err(code) => return code,
    };
    let text = match read_text(book) {
        Ok(t) => t,
        Err(e) => {
            eprintln!("frazaro: {e}");
            return ExitCode::from(2);
        }
    };
    if let Err(refusal) = frazaro_core::api::vocab_gate(&text, book, allow_raw) {
        eprintln!("{refusal}");
        return ExitCode::from(1);
    }
    let mut grammar = frazaro_core::english::Grammar::new(&prelude);
    match grammar.load_vocabulary_text(&text, book) {
        Ok(_rules) => {
            // `EnglishVocabStats`' line: the proofs ran at load, as the
            // reference runs them, and a failing one refused the load above.
            println!("{}", grammar.vocab_stats());
            let warnings = grammar.lint_warnings();
            if !warnings.is_empty() {
                print!("{}", grammar.lint_report());
            }
            ExitCode::SUCCESS
        }
        Err(refusal) => {
            eprintln!("{refusal}");
            ExitCode::from(1)
        }
    }
}

/// One book's proofs over the books before it: the earlier texts load first
/// as the doors load them (a failing proof there refuses, as a load would),
/// then the book under Collect, its own failures printed and counted. The
/// book's `(n, k)`, n proofs and k passed, or the refusal that stopped a load.
fn prove_over(
    prelude: &str,
    earlier: &[(&str, &str)],
    book: (&str, &str),
) -> Result<(u64, u64), frazaro_core::messages::Refusal> {
    let mut grammar = frazaro_core::english::Grammar::new(prelude);
    for (name, text) in earlier {
        grammar.load_vocabulary_text(text, name)?;
    }
    grammar.set_proof_mode(frazaro_core::english::grammar::ProofMode::Collect);
    let (t0, f0) = grammar.proofs_run();
    let before = grammar.proof_failures().len();
    grammar.load_vocabulary_text(book.1, book.0)?;
    let (t1, f1) = grammar.proofs_run();
    let n = (t1 + f1) - (t0 + f0);
    let failures = &grammar.proof_failures()[before..];
    for f in failures {
        println!("{}", f.refusal.text);
        println!();
    }
    Ok((n, n - failures.len() as u64))
}

/// `frazaro prove <folder>` (KERNEL.2): the folder's `distro.vla` read, the
/// base phrasebook proved alone as oracle 3 proves a file, then the overlay
/// and each dialect proved over the base as the doors load them, one line a
/// book (`<name>: PASS n/n`, `<name> over <base>: FAIL k/n`), a library
/// listed and not scored, and the last line the total, `PASS n/n` or
/// `FAIL k/n`, exit 0 or 1. The manifest's prelude is the prelude unless
/// `--prelude` names another. A folder with no `distro.vla`, or a manifest
/// this version cannot read, is refused through the catalogue; a file the
/// manifest names that is not there is refused as a named file is.
fn prove_distro(folder: &str, args: &[String], allow_raw: bool) -> ExitCode {
    use frazaro_core::distro::Book;
    let dir = std::path::Path::new(folder);
    let manifest = dir.join("distro.vla");
    let label = manifest.to_string_lossy().into_owned();
    if !manifest.is_file() {
        let edition = dir
            .file_name()
            .map(|n| n.to_string_lossy().into_owned())
            .unwrap_or_else(|| folder.to_string());
        eprintln!(
            "{}",
            frazaro_core::messages::raise(
                "distro-manifest-missing",
                &[("edition", &edition), ("path", &label)]
            )
        );
        return ExitCode::from(1);
    }
    let text = match read_text(&label) {
        Ok(t) => t,
        Err(e) => {
            eprintln!("frazaro: {e}");
            return ExitCode::from(2);
        }
    };
    let distro = match frazaro_core::distro::parse(&text, &label) {
        Ok(d) => d,
        Err(refusal) => {
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    };
    let prelude_path = match option_after(args, "--prelude") {
        Some(p) => p.to_string(),
        None => dir.join(&distro.prelude).to_string_lossy().into_owned(),
    };
    if !is_file(&prelude_path) {
        return refuse_missing("vla-file-not-found", &prelude_path);
    }
    let prelude = match read_text(&prelude_path) {
        Ok(p) => p,
        Err(e) => {
            eprintln!("frazaro: {e}");
            return ExitCode::from(2);
        }
    };
    // A book's text, read from where the manifest points and gated as any
    // phrasebook a door did not ship is gated.
    let read_book = |b: &Book| -> Result<String, ExitCode> {
        let path = dir.join(&b.path).to_string_lossy().into_owned();
        if !is_file(&path) {
            return Err(refuse_missing("english-vocab-file-not-found", &path));
        }
        let t = read_text(&path).map_err(|e| {
            eprintln!("frazaro: {e}");
            ExitCode::from(2)
        })?;
        if let Err(refusal) = frazaro_core::api::vocab_gate(&t, &path, allow_raw) {
            eprintln!("{refusal}");
            return Err(ExitCode::from(1));
        }
        Ok(t)
    };
    let base_text = match read_book(&distro.base) {
        Ok(t) => t,
        Err(code) => return code,
    };
    let base_name = distro.base.name.as_str();
    let (mut total, mut passed) = (0u64, 0u64);
    let mut line =
        |what: String, result: Result<(u64, u64), frazaro_core::messages::Refusal>| match result {
            Ok((n, k)) => {
                total += n;
                passed += k;
                if n == k {
                    println!("{what}: PASS {n}/{n}");
                } else {
                    println!("{what}: FAIL {k}/{n}");
                }
                true
            }
            Err(refusal) => {
                eprintln!("{refusal}");
                false
            }
        };
    if !line(
        base_name.to_string(),
        prove_over(&prelude, &[], (base_name, &base_text)),
    ) {
        return ExitCode::from(1);
    }
    let over: Vec<&Book> = distro
        .overlay
        .iter()
        .chain(distro.dialects.iter())
        .collect();
    for book in over {
        let text = match read_book(book) {
            Ok(t) => t,
            Err(code) => return code,
        };
        if !line(
            format!("{} over {base_name}", book.name),
            prove_over(
                &prelude,
                &[(base_name, &base_text)],
                (book.name.as_str(), &text),
            ),
        ) {
            return ExitCode::from(1);
        }
    }
    for lib in &distro.libraries {
        println!("{}: a library of macros, not scored", lib.name);
    }
    if passed == total {
        println!("PASS {total}/{total}");
        ExitCode::SUCCESS
    } else {
        println!("FAIL {passed}/{total}");
        ExitCode::from(1)
    }
}

/// `frazaro prove <phrasebook.vla> --prelude <prelude.vla> [--allow-raw]`:
/// the treaty's oracle 3. The phrasebook loads with every proof run and
/// every failure kept, each failure is printed as the reference would have
/// refused it, and the last line is `PASS n/n` or `FAIL k/n` (k passed of
/// n), exit 0 or 1. A load that refuses before its proofs (a library, a
/// malformed rule) prints the refusal and exits 1 with no verdict line.
fn prove(args: &[String]) -> ExitCode {
    let Some(book) = args.first() else {
        eprintln!(
            "usage: frazaro prove <phrasebook.vla|folder> [--prelude <prelude.vla>] [--allow-raw]"
        );
        return ExitCode::from(2);
    };
    let allow_raw = args.iter().any(|a| a == "--allow-raw");
    if std::path::Path::new(book).is_dir() {
        return prove_distro(book, args, allow_raw);
    }
    if !is_file(book) {
        return refuse_missing("english-vocab-file-not-found", book);
    }
    let text = match read_text(book) {
        Ok(t) => t,
        Err(e) => {
            eprintln!("frazaro: {e}");
            return ExitCode::from(2);
        }
    };
    // The treaty's oracle 3 is a phrasebook's proofs; an engine proof file
    // (scripts/proofs/) is PORT.9's, not attempted, which the runner
    // reads from exit 3.
    if !is_phrasebook_text(&text) {
        eprintln!(
            "frazaro: 'prove' attempts a phrasebook's proofs; engine proofs are not attempted in this version (PORT.9)"
        );
        return ExitCode::from(3);
    }
    // The contract is `prove <proofs.vla>` alone, so the prelude is found
    // beside the file or in its parent folder (scripts/polyglotta/x.vla
    // reads scripts/prelude.vla), else it is the one inside the door;
    // --prelude names another.
    let prelude_path = option_after(args, "--prelude")
        .map(str::to_string)
        .or_else(|| prelude_beside(book));
    let prelude = match prelude_path {
        Some(path) => {
            if !is_file(&path) {
                return refuse_missing("vla-file-not-found", &path);
            }
            match read_text(&path) {
                Ok(p) => p,
                Err(e) => {
                    eprintln!("frazaro: {e}");
                    return ExitCode::from(2);
                }
            }
        }
        None => BUILT_IN_PRELUDE.to_string(),
    };
    if let Err(refusal) = frazaro_core::api::vocab_gate(&text, book, allow_raw) {
        eprintln!("{refusal}");
        return ExitCode::from(1);
    }
    let mut grammar = frazaro_core::english::Grammar::new(&prelude);
    grammar.set_proof_mode(frazaro_core::english::grammar::ProofMode::Collect);
    match grammar.load_vocabulary_text(&text, book) {
        Ok(_rules) => {
            let (tests, fails) = grammar.proofs_run();
            let n = tests + fails;
            let failures = grammar.proof_failures();
            for f in failures {
                println!("{}", f.refusal.text);
                println!();
            }
            let k = n - failures.len() as u64;
            if failures.is_empty() {
                println!("PASS {n}/{n}");
                ExitCode::SUCCESS
            } else {
                println!("FAIL {k}/{n}");
                ExitCode::from(1)
            }
        }
        Err(refusal) => {
            eprintln!("{refusal}");
            ExitCode::from(1)
        }
    }
}

/// `frazaro translate-vla|translate-vba <program.txt> [--prelude <prelude.vla>]
/// [--phrasebook <file.vla> ...] [--allow-raw]`: the treaty's oracles 1 and
/// 1a. Each phrasebook loads in order, its proofs run as the add-in runs
/// them (a failing proof refuses, as EnglishLoadVocabulary does), then
/// EnglishToVla (or EnglishToVba: its text compiled with the prelude) writes
/// to stdout. A refusal goes to stderr with exit 1.
fn translate(kind: &str, args: &[String]) -> ExitCode {
    let Some(program) = args.first() else {
        eprintln!(
            "usage: frazaro {kind} <program.txt> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] [--allow-raw]"
        );
        return ExitCode::from(2);
    };
    let allow_raw = args.iter().any(|a| a == "--allow-raw");
    if !is_file(program) {
        return refuse_missing("english-program-file-not-found", program);
    }
    let prelude = match prelude_of(args) {
        Ok(p) => p,
        Err(code) => return code,
    };
    let text = match read_text(program) {
        Ok(t) => t,
        Err(e) => {
            eprintln!("frazaro: {e}");
            return ExitCode::from(2);
        }
    };
    let grammar = match load_books(&prelude, args, allow_raw) {
        Ok((g, _)) => g,
        Err(code) => return code,
    };
    let out = if kind == "translate-vla" {
        grammar.translate_program(&text).map(|t| t.vla)
    } else {
        grammar.translate_program_to_vba(&text)
    };
    match out {
        Ok(s) => {
            print!("{s}");
            ExitCode::SUCCESS
        }
        Err(refusal) => {
            eprintln!("{refusal}");
            ExitCode::from(1)
        }
    }
}

/// The phrasebooks a command loads, in order, as (name, text): the files
/// --phrasebook names, each read and passed through the door's two gates
/// (`api::vocab_gate`); `english.vla` with no such file beside the caller is
/// the one inside the door, as is the whole list when no --phrasebook is
/// given. The exit code to end the command with comes back as the error.
fn read_books(args: &[String], allow_raw: bool) -> Result<Vec<(String, String)>, ExitCode> {
    let named: Vec<&str> = args
        .windows(2)
        .filter(|w| w[0] == "--phrasebook")
        .map(|w| w[1].as_str())
        .collect();
    let built_in = || {
        (
            BUILT_IN_ENGLISH_NAME.to_string(),
            BUILT_IN_ENGLISH.to_string(),
        )
    };
    if named.is_empty() {
        return Ok(vec![built_in()]);
    }
    let mut books = Vec::with_capacity(named.len());
    for book in named {
        if !is_file(book) {
            if book == "english.vla" {
                books.push(built_in());
                continue;
            }
            return Err(refuse_missing("english-vocab-file-not-found", book));
        }
        let vocab = read_text(book).map_err(|e| {
            eprintln!("frazaro: {e}");
            ExitCode::from(2)
        })?;
        if let Err(refusal) = frazaro_core::api::vocab_gate(&vocab, book, allow_raw) {
            eprintln!("{refusal}");
            return Err(ExitCode::from(1));
        }
        books.push((book.to_string(), vocab));
    }
    Ok(books)
}

/// The grammar a command translates with: the prelude, then each phrasebook
/// text loaded in order under its name, its proofs run; the first refusal
/// ends the command, and the exit code to end it with comes back as the
/// error. The texts come back too, for the build stamp.
fn load_books(
    prelude: &str,
    args: &[String],
    allow_raw: bool,
) -> Result<(frazaro_core::english::Grammar, Vec<String>), ExitCode> {
    let books = read_books(args, allow_raw)?;
    let mut grammar = frazaro_core::english::Grammar::new(prelude);
    for (name, vocab) in &books {
        if let Err(refusal) = grammar.load_vocabulary_text(vocab, name) {
            eprintln!("{refusal}");
            return Err(ExitCode::from(1));
        }
    }
    Ok((grammar, books.into_iter().map(|(_, text)| text).collect()))
}

/// `frazaro rebuild` (PORT.7, slice 7c): a built workbook read back, its
/// stamp checked against its sentences and the files given, the build done
/// again and compared whole; one line, yes or no with why, exit 0 or 1. A
/// file that is not a build this core can verify is refused through the
/// catalogue.
fn rebuild(args: &[String]) -> ExitCode {
    let Some(file) = args.first() else {
        eprintln!(
            "usage: frazaro rebuild <file.xlsx> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] [--allow-raw]"
        );
        return ExitCode::from(2);
    };
    let allow_raw = args.iter().any(|a| a == "--allow-raw");
    if !is_file(file) {
        return refuse_missing("vla-file-not-found", file);
    }
    let prelude_text = match prelude_of(args) {
        Ok(p) => p,
        Err(code) => return code,
    };
    let bytes = match std::fs::read(file) {
        Ok(b) => b,
        Err(e) => {
            eprintln!("frazaro: cannot read {file}: {e}");
            return ExitCode::from(2);
        }
    };
    let books = match read_books(args, allow_raw) {
        Ok(b) => b,
        Err(code) => return code,
    };
    let texts: Vec<&str> = books.iter().map(|(_, text)| text.as_str()).collect();
    match frazaro_core::api::english_rebuild_xlsx(&bytes, &prelude_text, &texts) {
        Ok(r) => {
            println!("{}", r.line());
            if r.matches {
                ExitCode::SUCCESS
            } else {
                ExitCode::from(1)
            }
        }
        Err(r) => {
            eprintln!("{}", r.refusal);
            ExitCode::from(1)
        }
    }
}

/// `frazaro build` (PORT.7): the program translated as translate-vla
/// translates it, then written as a workbook at --out. The door writes the
/// one file and nothing else; a file already there is refused through the
/// catalogue unless --replace says to replace it.
fn build(args: &[String]) -> ExitCode {
    let (Some(program), Some(out)) = (args.first(), option_after(args, "--out")) else {
        eprintln!(
            "usage: frazaro build <program.txt> [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] --out <file.xlsx> [--into <model.xlsx>] [--replace] [--allow-raw]"
        );
        return ExitCode::from(2);
    };
    let allow_raw = args.iter().any(|a| a == "--allow-raw");
    let replace = args.iter().any(|a| a == "--replace");
    let into = option_after(args, "--into");
    if !is_file(program) {
        return refuse_missing("english-program-file-not-found", program);
    }
    let prelude_text = match prelude_of(args) {
        Ok(p) => p,
        Err(code) => return code,
    };
    if let Some(model) = into {
        if !is_file(model) {
            return refuse_missing("vla-file-not-found", model);
        }
    }
    if std::path::Path::new(out).exists() && !replace {
        eprintln!(
            "{}",
            frazaro_core::messages::raise("build-output-exists", &[("path", out)])
        );
        return ExitCode::from(1);
    }
    let text = match read_text(program) {
        Ok(t) => t,
        Err(e) => {
            eprintln!("frazaro: {e}");
            return ExitCode::from(2);
        }
    };
    let (grammar, texts) = match load_books(&prelude_text, args, allow_raw) {
        Ok(gt) => gt,
        Err(code) => return code,
    };
    let translation = match grammar.translate_program(&text) {
        Ok(t) => t,
        Err(refusal) => {
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    };
    let texts: Vec<&str> = texts.iter().map(String::as_str).collect();
    let built = match into {
        None => frazaro_core::build::build_xlsx(&text, &translation.vla, &prelude_text, &texts),
        Some(model) => match std::fs::read(model) {
            Ok(bytes) => frazaro_core::build::build_xlsx_into(
                &text,
                &translation.vla,
                &prelude_text,
                &texts,
                bytes,
                model,
            ),
            Err(e) => {
                eprintln!("frazaro: cannot read {model}: {e}");
                return ExitCode::from(2);
            }
        },
    };
    let bytes = match built {
        Ok(b) => b,
        Err(refusal) => {
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    };
    if let Err(e) = std::fs::write(out, &bytes) {
        eprintln!("frazaro: cannot write {out}: {e}");
        return ExitCode::from(2);
    }
    // The file's own digest, for a reader to compare with another door's
    // (the page shows the same digest beside its download, slice 7e).
    println!(
        "wrote {out}: {} bytes, sha256 {}",
        bytes.len(),
        frazaro_core::sha256::sha256_hex(&bytes)
    );
    ExitCode::SUCCESS
}

/// `frazaro view <program.txt> --sheet <name> [--window <A1:F20>] ...`
/// (KERNEL.4): the program translated as translate-vla translates it and
/// built into the sheet model as build builds it, nothing written, and one
/// window of one sheet printed as the view record, one form a line in the
/// fixed order; without --window, the sheet's whole extent. A refusal, the
/// translation's, the build's or the view's, goes to stderr with exit 1; a
/// missing --sheet is a usage error.
fn view(args: &[String]) -> ExitCode {
    let (Some(program), Some(sheet)) = (args.first(), option_after(args, "--sheet")) else {
        eprintln!(
            "usage: frazaro view <program.txt> --sheet <name> [--window <A1:F20>] [--prelude <prelude.vla>] [--phrasebook <file.vla> ...] [--allow-raw]"
        );
        return ExitCode::from(2);
    };
    let allow_raw = args.iter().any(|a| a == "--allow-raw");
    let window = option_after(args, "--window");
    if !is_file(program) {
        return refuse_missing("english-program-file-not-found", program);
    }
    let prelude_text = match prelude_of(args) {
        Ok(p) => p,
        Err(code) => return code,
    };
    let text = match read_text(program) {
        Ok(t) => t,
        Err(e) => {
            eprintln!("frazaro: {e}");
            return ExitCode::from(2);
        }
    };
    let (grammar, texts) = match load_books(&prelude_text, args, allow_raw) {
        Ok(gt) => gt,
        Err(code) => return code,
    };
    let translation = match grammar.translate_program(&text) {
        Ok(t) => t,
        Err(refusal) => {
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    };
    let texts: Vec<&str> = texts.iter().map(String::as_str).collect();
    let model =
        match frazaro_core::build::build_workbook(&text, &translation.vla, &prelude_text, &texts) {
            Ok(wb) => wb,
            Err(refusal) => {
                eprintln!("{refusal}");
                return ExitCode::from(1);
            }
        };
    let window = match frazaro_core::view::window_of(&model, sheet, window) {
        Ok(w) => w,
        Err(refusal) => {
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    };
    // KERNEL.7: the model recalculated under Excel's library, so each
    // formula row carries its value row.
    let library = frazaro_core::excel::library();
    let calc = frazaro_core::calc::Calc::run(&model, &library);
    print!(
        "{}",
        frazaro_core::view::view_text_valued(&model, &window, &calc)
    );
    ExitCode::SUCCESS
}

/// Milliseconds since `since`, for the counts' lines.
fn ms_since(since: std::time::Instant) -> f64 {
    since.elapsed().as_secs_f64() * 1000.0
}

/// `frazaro reflect <file.xlsx> [--looks] [--counts] [--cone <Sheet!A1> ...]`
/// (PORT.8, slices 8a and 8b): the workbook's relations to stdout in the
/// fixed order, streamed sheet by sheet through the core's reader, which
/// holds no model of the workbook. With --counts, counts and times alone:
/// one line a sheet by position and one for the workbook, AXM.1's
/// discipline (no file name, sheet name, address, formula text or value
/// leaves the machine), which is how the reader gives that measurement its
/// second number; from 8b the distinct formulas in R1C1 and the unreadable
/// calls are among them. With --cone, the one exception to streaming: an
/// index of every formula is built in one walk and each root's cone is
/// sized through it, counts alone, the root being the one address printed
/// because the caller typed it. With --looks (KERNEL.57), the workbook as
/// the record prints each sheet whole, its looks among its rows, and on
/// stderr what the record could not hold; with --counts beside it, each
/// line gains its looks' counts. A refusal goes to stderr with exit 1; the
/// rows printed before it stand, since the read streams.
fn reflect(args: &[String]) -> ExitCode {
    const USAGE_LINE: &str = "usage: frazaro reflect <file.xlsx|.ods> [--looks] [--git] [--counts] [--functions] [--cone <Sheet!A1> ...]";
    let usage = || {
        eprintln!("{USAGE_LINE}");
        ExitCode::from(2)
    };
    let (mut counts, mut functions, mut looks) = (false, false, false);
    let mut cones: Vec<String> = Vec::new();
    let mut files: Vec<&String> = Vec::new();
    // Under --git the file is the last word, which git wrote, whatever it
    // looks like; a word this version does not know is refused and never
    // passed over (PORT.19).
    let git = args.iter().any(|a| a == "--git");
    let words = args.len() - usize::from(git);
    let mut at = 0;
    while at < words {
        match args[at].as_str() {
            "--counts" => counts = true,
            "--functions" => functions = true,
            "--looks" => looks = true,
            "--git" => {}
            "--cone" => {
                at += 1;
                match args[..words].get(at) {
                    Some(root) => cones.push(root.clone()),
                    None => return usage(),
                }
            }
            word if word.starts_with("--") => return usage(),
            _ => files.push(&args[at]),
        }
        at += 1;
    }
    if git {
        files.extend(args.last().filter(|a| *a != "--git"));
    }
    let [file] = files[..] else {
        return usage();
    };
    if git {
        if counts || functions || !cones.is_empty() {
            eprintln!("{USAGE_LINE}");
            eprintln!("frazaro: --git prints the rows, with --looks their looks; it goes with no other word");
            return ExitCode::from(2);
        }
        return reflect_for_git(file, looks);
    }
    // The looks are the record's rows; a cone or a histogram reads none.
    if looks && (functions || !cones.is_empty()) {
        eprintln!("{USAGE_LINE}");
        eprintln!("frazaro: --looks prints the rows or, with --counts, their counts; --cone and --functions read no look");
        return ExitCode::from(2);
    }
    if !is_file(file) {
        return refuse_missing("vla-file-not-found", file);
    }
    let bytes = match std::fs::read(file) {
        Ok(b) => b,
        Err(e) => {
            eprintln!("frazaro: cannot read {file}: {e}");
            return ExitCode::from(2);
        }
    };
    let opened = std::time::Instant::now();
    let package = match frazaro_core::reflect::open(&bytes, file) {
        Ok(p) => p,
        Err(refusal) => {
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    };
    let open_ms = ms_since(opened);
    if functions {
        // KERNEL.6's instrument (built with KERNEL.7): the functions the
        // formulas call, each the number of cells calling it, counts alone.
        let mut histogram = frazaro_core::reflect::histogram::Histogram::default();
        for i in 0..package.sheets().len() {
            if let Err(refusal) = package.walk_sheet(i, &mut histogram) {
                eprintln!("{refusal}");
                return ExitCode::from(1);
            }
        }
        print!("{}", histogram.text());
        return ExitCode::SUCCESS;
    }
    if counts {
        let (mut cells, mut formulas, mut arrays, mut unreadable, mut part_bytes) =
            (0u64, 0u64, 0u64, 0u64, 0usize);
        let mut book_distinct: std::collections::HashSet<String> = std::collections::HashSet::new();
        let mut read_ms = 0.0f64;
        let mut book_looks = frazaro_core::reflect::LooksStats::default();
        for i in 0..package.sheets().len() {
            let started = std::time::Instant::now();
            let walked = if looks {
                package
                    .walk_sheet_looks(i, &mut frazaro_core::reflect::Discard, &mut book_distinct)
                    .map(|(s, l)| (s, Some(l)))
            } else {
                package
                    .walk_sheet_with(i, &mut frazaro_core::reflect::Discard, &mut book_distinct)
                    .map(|s| (s, None))
            };
            let (s, sheet_looks) = match walked {
                Ok(walked) => walked,
                Err(refusal) => {
                    eprintln!("{refusal}");
                    return ExitCode::from(1);
                }
            };
            let took = ms_since(started);
            // KERNEL.57: under --looks, the sheet's looks' counts.
            let looks_line = match &sheet_looks {
                Some(l) => {
                    book_looks.add(l);
                    format!(" {}", l.line())
                }
                None => String::new(),
            };
            println!(
                "sheet {}: cells {} formulas {} distinct-r1c1 {} unreadable {} arrays {} rows {} columns {} bytes {}{looks_line} read {took:.1} ms",
                i + 1,
                s.cells,
                s.formulas,
                s.distinct_r1c1,
                s.unreadable,
                s.array_anchors,
                s.rows,
                s.columns,
                s.part_bytes
            );
            cells += s.cells;
            formulas += s.formulas;
            arrays += s.array_anchors;
            unreadable += s.unreadable;
            part_bytes += s.part_bytes;
            read_ms += took;
        }
        let summary = package.summary();
        let looks_line = if looks {
            format!(" {}", book_looks.line())
        } else {
            String::new()
        };
        println!(
            "workbook: sheets {} cells {cells} formulas {formulas} distinct-r1c1 {} unreadable {unreadable} arrays {arrays} names {} placeholders {} tables {} books {} strings {} bytes {part_bytes} string-bytes {}{looks_line} open {open_ms:.1} ms read {read_ms:.1} ms",
            package.sheets().len(),
            book_distinct.len(),
            summary.names,
            summary.placeholders,
            summary.tables,
            summary.external_books,
            summary.strings,
            summary.string_bytes
        );
        return ExitCode::SUCCESS;
    }
    if !cones.is_empty() {
        let mut index = frazaro_core::reflect::cone::Index::new(package.as_ref());
        let started = std::time::Instant::now();
        for i in 0..package.sheets().len() {
            if let Err(refusal) = package.walk_sheet(i, &mut index) {
                eprintln!("{refusal}");
                return ExitCode::from(1);
            }
        }
        let indexed_ms = ms_since(started);
        for root in &cones {
            let Some((sheet, row, col)) = frazaro_core::refers::parse_home(root) else {
                eprintln!("frazaro: --cone wants a cell as Sheet!A1 or 'Q1 Data'!A1, not {root}");
                return ExitCode::from(2);
            };
            let wanted = frazaro_core::intrinsics::fold(&sheet);
            let Some(s) = package
                .sheets()
                .iter()
                .position(|info| frazaro_core::intrinsics::fold(&info.name) == wanted)
            else {
                eprintln!("frazaro: --cone {root}: the workbook has no sheet so named");
                return ExitCode::from(2);
            };
            let started = std::time::Instant::now();
            let stats = frazaro_core::reflect::cone::cone(&index, package.as_ref(), s, row, col);
            println!(
                "cone {root}: {} indexed {indexed_ms:.1} ms walked {:.1} ms",
                stats.line(),
                ms_since(started)
            );
        }
        return ExitCode::SUCCESS;
    }
    let mut out = Lines {
        out: std::io::BufWriter::new(std::io::stdout().lock()),
        last: None,
        one_line: false,
    };
    package.header_rows(&mut out);
    let mut book_distinct: std::collections::HashSet<String> = std::collections::HashSet::new();
    let mut left = frazaro_core::reflect::LooksStats::default();
    for i in 0..package.sheets().len() {
        let walked = if looks {
            package
                .walk_sheet_looks(i, &mut out, &mut book_distinct)
                .map(|(_, l)| left.add(&l))
        } else {
            package.walk_sheet(i, &mut out).map(|_| ())
        };
        if let Err(refusal) = walked {
            let _ = out.flush();
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    }
    if out.flush().is_err() {
        return ExitCode::from(2);
    }
    // KERNEL.57: what the record could not hold, said beside the rows
    // (SD-30), the rows on stdout loading unchanged.
    if let Some(note) = left.note() {
        eprintln!("frazaro: {note}");
    }
    ExitCode::SUCCESS
}

/// The rows to stdout, each held until the next, so that an array
/// formula's kind, told right after its formula row, writes its word into
/// it (KERNEL.55); each one line whatever its text holds, where git asks
/// (PORT.19).
struct Lines<W: Write> {
    out: W,
    last: Option<String>,
    one_line: bool,
}
impl<W: Write> Lines<W> {
    fn put(&mut self, line: String) {
        let line = if self.one_line {
            print::one_line(&line)
        } else {
            line
        };
        if let Some(held) = self.last.replace(line) {
            let _ = writeln!(self.out, "{held}");
        }
    }

    fn flush(&mut self) -> std::io::Result<()> {
        if let Some(held) = self.last.take() {
            writeln!(self.out, "{held}")?;
        }
        self.out.flush()
    }
}
impl<W: Write> Sink for Lines<W> {
    fn row(&mut self, row: &Row<'_>) {
        self.put(print::line(row));
    }

    fn record(&mut self, record: &Record<'_>) {
        self.put(print::record_line(record));
    }

    fn array(&mut self, sheet: &str, addr: &str, kind: ArrayKind) {
        let head = format!("(formula {} {} ", print::quoted(sheet), print::quoted(addr));
        if let Some(held) = self.last.as_mut().filter(|l| l.starts_with(&head)) {
            let word = match kind {
                ArrayKind::Dynamic => " dynamic",
                ArrayKind::Legacy => " array",
            };
            held.insert_str(held.len() - 1, word);
        }
    }

    fn spilled(&mut self, sheet: &str, addr: &str, value: &Value) {
        self.record(&Record::Value {
            sheet,
            addr,
            value: &print::datum(value),
        });
    }
}

/// `frazaro reflect --git <file>` (PORT.19): the rows for git's text
/// conversion, which git compares, searches and blames by the line. Each fact
/// is one line. A file that does not read is a row that says so, by the
/// file's own name and not the folder of the copy git made, and the exit is
/// 0: any other ends git's whole command.
fn reflect_for_git(file: &str, looks: bool) -> ExitCode {
    let name = std::path::Path::new(file)
        .file_name()
        .map_or(file.into(), |n| n.to_string_lossy());
    let mut out = Lines {
        out: std::io::BufWriter::new(std::io::stdout().lock()),
        last: None,
        one_line: true,
    };
    let walked = std::fs::read(file)
        .map_err(|e| format!("{name} could not be read: {e}"))
        .and_then(|bytes| {
            let package = frazaro_core::reflect::open(&bytes, &name).map_err(|r| r.text)?;
            package.header_rows(&mut out);
            let mut distinct = std::collections::HashSet::new();
            for i in 0..package.sheets().len() {
                let walked = if looks {
                    package
                        .walk_sheet_looks(i, &mut out, &mut distinct)
                        .map(|_| ())
                } else {
                    package.walk_sheet(i, &mut out).map(|_| ())
                };
                walked.map_err(|r| r.text)?;
            }
            Ok(())
        });
    if let Err(words) = walked {
        out.put(format!(
            "(refused {} {})",
            print::quoted(&name),
            print::quoted(&words)
        ));
    }
    // A pager closed early is no failure of the file's.
    let _ = out.flush();
    ExitCode::SUCCESS
}

/// `frazaro diff <old.xlsx> <new.xlsx> [--counts]` (PORT.8, slice 8c): both
/// files opened as `reflect` opens them, the difference streamed one row a
/// line in the fixed order, or with `--counts` one line of counts and times.
/// Exit 0 whenever the comparison ran, rows or none; a refusal exits 1 and
/// the rows before it stand; a usage error or an unreadable file exits 2.
/// Rows and columns that moved are found first and say one row each, unless
/// `--by-address` (PORT.19, slice 2); `--git` answers git, which writes its
/// own arguments after the word (slice 1, `git.rs`).
fn diff(args: &[String]) -> ExitCode {
    const USAGE_LINE: &str = "usage: frazaro diff <old.xlsx|.ods> <new.xlsx|.ods> [--by-address] [--counts]\n       frazaro diff [--by-address] --git <git's own arguments>";
    if let Some(at) = args.iter().position(|a| a == "--git") {
        let by_address = match &args[..at] {
            [] => false,
            [word] if word == "--by-address" => true,
            _ => {
                eprintln!("{USAGE_LINE}");
                return ExitCode::from(2);
            }
        };
        let Some(asked) = git::asked(&args[at + 1..]) else {
            eprintln!("{USAGE_LINE}");
            eprintln!("frazaro: --git is the last word of git's setting, diff.<name>.command; git writes the rest");
            return ExitCode::from(2);
        };
        let mut out = std::io::BufWriter::new(std::io::stdout().lock());
        git::answer(&asked, by_address, &mut out);
        // A pager closed early is no failure of the file's.
        let _ = out.flush();
        return ExitCode::SUCCESS;
    }
    let mut files: Vec<&str> = Vec::new();
    let mut counts = false;
    let mut by_address = false;
    for a in args {
        if a == "--counts" {
            counts = true;
        } else if a == "--by-address" {
            by_address = true;
        } else if a.starts_with("--") || files.len() == 2 {
            eprintln!("{USAGE_LINE}");
            return ExitCode::from(2);
        } else {
            files.push(a);
        }
    }
    if files.len() != 2 {
        eprintln!("{USAGE_LINE}");
        return ExitCode::from(2);
    }
    let mut bytes: Vec<Vec<u8>> = Vec::new();
    for file in &files {
        if !is_file(file) {
            return refuse_missing("vla-file-not-found", file);
        }
        match std::fs::read(file) {
            Ok(b) => bytes.push(b),
            Err(e) => {
                eprintln!("frazaro: cannot read {file}: {e}");
                return ExitCode::from(2);
            }
        }
    }
    let opened = std::time::Instant::now();
    let mut packages = Vec::new();
    for (i, file) in files.iter().enumerate() {
        match frazaro_core::reflect::open(&bytes[i], file) {
            Ok(p) => packages.push(p),
            Err(refusal) => {
                eprintln!("{refusal}");
                return ExitCode::from(1);
            }
        }
    }
    let open_ms = ms_since(opened);
    let (old, new) = (packages[0].as_ref(), packages[1].as_ref());
    use frazaro_core::reflect::diff::{self as d, ChangeSink};
    let compare = if by_address {
        d::diff_by_address
    } else {
        d::diff
    };
    if counts {
        let started = std::time::Instant::now();
        return match compare(old, new, &mut d::Discard) {
            Ok(stats) => {
                println!(
                    "diff: {} open {open_ms:.1} ms compared {:.1} ms",
                    stats.line(),
                    ms_since(started)
                );
                ExitCode::SUCCESS
            }
            Err(refusal) => {
                eprintln!("{refusal}");
                ExitCode::from(1)
            }
        };
    }
    struct Changes<W: Write>(W);
    impl<W: Write> ChangeSink for Changes<W> {
        fn change(&mut self, change: &d::Change<'_>) {
            let _ = writeln!(self.0, "{}", d::line(change));
        }
    }
    let mut out = Changes(std::io::BufWriter::new(std::io::stdout().lock()));
    if let Err(refusal) = compare(old, new, &mut out) {
        let _ = out.0.flush();
        eprintln!("{refusal}");
        return ExitCode::from(1);
    }
    if out.0.flush().is_err() {
        return ExitCode::from(2);
    }
    ExitCode::SUCCESS
}

/// `frazaro audit <file.xlsx> [--counts]` (PORT.8, slice 8d): the file read
/// as `reflect` reads it into the audit's index, then the six walks, one
/// finding a line in the fixed order, or with `--counts` one line of counts
/// and times. Exit 0 whenever the walks ran, findings or none; a refusal
/// exits 1; a usage error or an unreadable file exits 2.
fn audit(args: &[String]) -> ExitCode {
    const USAGE_LINE: &str = "usage: frazaro audit <file.xlsx|.ods> [--counts]";
    let mut file: Option<&str> = None;
    let mut counts = false;
    for a in args {
        if a == "--counts" {
            counts = true;
        } else if a.starts_with("--") || file.is_some() {
            eprintln!("{USAGE_LINE}");
            return ExitCode::from(2);
        } else {
            file = Some(a);
        }
    }
    let Some(file) = file else {
        eprintln!("{USAGE_LINE}");
        return ExitCode::from(2);
    };
    if !is_file(file) {
        return refuse_missing("vla-file-not-found", file);
    }
    let bytes = match std::fs::read(file) {
        Ok(b) => b,
        Err(e) => {
            eprintln!("frazaro: cannot read {file}: {e}");
            return ExitCode::from(2);
        }
    };
    let opened = std::time::Instant::now();
    let package = match frazaro_core::reflect::open(&bytes, file) {
        Ok(p) => p,
        Err(refusal) => {
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    };
    let open_ms = ms_since(opened);
    use frazaro_core::reflect::audit::{self as au, FindingSink};
    let started = std::time::Instant::now();
    let mut index = au::AuditIndex::new(package.as_ref());
    for i in 0..package.sheets().len() {
        if let Err(refusal) = package.walk_sheet(i, &mut index) {
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    }
    let indexed_ms = ms_since(started);
    if counts {
        let started = std::time::Instant::now();
        let stats = au::audit(&index, package.as_ref(), &mut au::Discard);
        println!(
            "audit: {} open {open_ms:.1} ms indexed {indexed_ms:.1} ms walked {:.1} ms",
            stats.line(),
            ms_since(started)
        );
        return ExitCode::SUCCESS;
    }
    use std::io::Write;
    struct Findings<W: Write>(W);
    impl<W: Write> FindingSink for Findings<W> {
        fn finding(&mut self, finding: &au::Finding<'_>) {
            let _ = writeln!(self.0, "{}", au::line(finding));
        }
    }
    let mut out = Findings(std::io::BufWriter::new(std::io::stdout().lock()));
    au::audit(&index, package.as_ref(), &mut out);
    if out.0.flush().is_err() {
        return ExitCode::from(2);
    }
    ExitCode::SUCCESS
}

/// `frazaro calc <file.xlsx|.ods> [--counts | --shapes]` (KERNEL.7): the
/// file read as `reflect` reads it into the grid, every formula computed by
/// the language's evaluator under Excel's library (`frazaro_core::excel`),
/// and one `calc` row per formula cell in the fixed order, the computed
/// value against the host's cached one with the verdict, every cycle named
/// first; with `--counts`, one line of counts and times; with `--shapes`,
/// nothing computed and the grid's census printed, the plan an engine's
/// machine makes of it (KERNEL.30). Exit 0 whenever the calculation or the
/// plan ran, agree or differ; a refusal exits 1; a usage error, the two
/// flags together among them, or an unreadable file exits 2.
fn calc(args: &[String]) -> ExitCode {
    const USAGE_LINE: &str = "usage: frazaro calc <file.xlsx|.ods> [--counts | --shapes]";
    let mut file: Option<&str> = None;
    let mut counts = false;
    let mut shapes = false;
    for a in args {
        if a == "--counts" {
            counts = true;
        } else if a == "--shapes" {
            shapes = true;
        } else if a.starts_with("--") || file.is_some() {
            eprintln!("{USAGE_LINE}");
            return ExitCode::from(2);
        } else {
            file = Some(a);
        }
    }
    let Some(file) = file.filter(|_| !(counts && shapes)) else {
        eprintln!("{USAGE_LINE}");
        return ExitCode::from(2);
    };
    if !is_file(file) {
        return refuse_missing("vla-file-not-found", file);
    }
    let bytes = match std::fs::read(file) {
        Ok(b) => b,
        Err(e) => {
            eprintln!("frazaro: cannot read {file}: {e}");
            return ExitCode::from(2);
        }
    };
    let opened = std::time::Instant::now();
    let (collected, date1904) = match frazaro_core::reflect::calc::collect_dated(&bytes, file) {
        Ok(c) => c,
        Err(refusal) => {
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    };
    let read_ms = ms_since(opened);
    // A workbook counting its dates from 1904 has its calendar's functions
    // labelled (KERNEL.8, slice d).
    let excel = frazaro_core::excel::library();
    let library = frazaro_core::reflect::calc::dated(&excel, date1904);
    if shapes {
        print!(
            "{}",
            frazaro_core::reflect::calc::census_of(&collected, &library)
        );
        return ExitCode::SUCCESS;
    }
    let started = std::time::Instant::now();
    let (rows, tally) = frazaro_core::reflect::calc::rows_of(&collected, &library);
    if counts {
        println!(
            "calc: {} read {read_ms:.1} ms calc {:.1} ms",
            tally.line(),
            ms_since(started)
        );
        return ExitCode::SUCCESS;
    }
    print!("{rows}");
    ExitCode::SUCCESS
}

fn main() -> ExitCode {
    let args: Vec<String> = std::env::args().skip(1).collect();
    match args.first().map(String::as_str) {
        Some("compile") => compile(&args[1..]),
        Some("load") => load(&args[1..]),
        Some("prove") => prove(&args[1..]),
        Some("audit-phrasebook") => phrasebook::audit_phrasebook(&args[1..]),
        Some("diff-phrasebook") => phrasebook_diff::diff_phrasebook(&args[1..]),
        Some("translate-vla") => translate("translate-vla", &args[1..]),
        Some("translate-vba") => translate("translate-vba", &args[1..]),
        Some("build") => build(&args[1..]),
        Some("rebuild") => rebuild(&args[1..]),
        Some("reflect") => reflect(&args[1..]),
        Some("diff") => diff(&args[1..]),
        Some("audit") => audit(&args[1..]),
        Some("view") => view(&args[1..]),
        Some("calc") => calc(&args[1..]),
        Some("version") | Some("--version") | Some("-V") => {
            let core = frazaro_core::version();
            let abi = frazaro_core::frazaro_abi_version();
            println!("frazaro {core} (core abi {abi})");
            ExitCode::SUCCESS
        }
        None | Some("help") | Some("--help") | Some("-h") => {
            print!("{USAGE}");
            ExitCode::SUCCESS
        }
        Some(other) => {
            eprintln!(
                "frazaro: '{other}' is not a command in this version; \
                 'frazaro help' lists the commands."
            );
            ExitCode::from(2)
        }
    }
}
