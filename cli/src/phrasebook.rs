//! The phrasebook audit at the door: `frazaro audit-phrasebook` (F.4), the
//! first gate of the add-in's build asked without Excel.
//!
//! `VlaBuildAddin` loads an edition's phrasebooks in order, every proof run,
//! and refuses the build on any line of `EnglishAuditPhrasebook`: a rule
//! whose every sentence an earlier rule reads, a word of a rule that the
//! expression before it would take, a word dropped before a slot. No proof
//! shows any of the three. The core asks the same of the same texts
//! (`frazaro_core::english::audit`), and this is its command: the
//! phrasebooks named, loaded in that order and audited whole, or a distro's
//! folder, each book of it audited as `prove` proves it.
//!
//! The door reads the files and prints; what a line says is the core's, in
//! the reference's words.

use std::process::ExitCode;

use frazaro_core::english::{audit, Grammar};
use frazaro_core::messages::Refusal;

use super::{
    is_file, option_after, read_text, refuse_missing, BUILT_IN_ENGLISH, BUILT_IN_ENGLISH_NAME,
    BUILT_IN_PRELUDE,
};

const USAGE_LINES: &str = "\
usage: frazaro audit-phrasebook <phrasebook.vla> [<phrasebook.vla> ...] [--prelude <prelude.vla>] [--allow-raw]
       frazaro audit-phrasebook <folder> [--prelude <prelude.vla>] [--allow-raw]";

/// One chain audited: the books, each a name and its text, loaded in order
/// into a fresh grammar as the doors load them, every proof run (a failing
/// one refuses, as a load would), and the audit's lines of the whole.
pub fn audit_chain(prelude: &str, chain: &[(&str, &str)]) -> Result<Vec<String>, Refusal> {
    let mut grammar = Grammar::new(prelude);
    for (name, text) in chain {
        grammar.load_vocabulary_text(text, name)?;
    }
    Ok(audit::lines(&grammar))
}

/// The lines a book adds to the books before it: those of the chain that
/// ends with it, less the lines those books have alone, each taken away
/// once. A folder's base is audited alone first, so a line of the base is
/// said once, under the base, and a book over it answers for its own rules.
pub fn added(whole: Vec<String>, earlier: &[String]) -> Vec<String> {
    let mut left: Vec<&String> = earlier.iter().collect();
    whole
        .into_iter()
        .filter(|line| match left.iter().position(|e| *e == line) {
            Some(at) => {
                left.swap_remove(at);
                false
            }
            None => true,
        })
        .collect()
}

/// A verdict: `CLEAN`, or `DEFECTS n`, the build's own two words for a
/// phrasebook ("audited clean", "has authoring defects").
pub fn verdict(lines: usize) -> String {
    if lines == 0 {
        "CLEAN".to_string()
    } else {
        format!("DEFECTS {lines}")
    }
}

fn print_lines(lines: &[String]) {
    for line in lines {
        println!("AUDIT: {line}");
    }
}

/// What the command was given: the words that are no option, and the two
/// options; a word this version does not know is a usage error, never passed
/// over.
struct Asked<'a> {
    books: Vec<&'a str>,
    prelude: Option<&'a str>,
    allow_raw: bool,
}

fn asked(args: &[String]) -> Option<Asked<'_>> {
    let mut asked = Asked {
        books: Vec::new(),
        prelude: option_after(args, "--prelude"),
        allow_raw: false,
    };
    let mut at = 0;
    while at < args.len() {
        match args[at].as_str() {
            "--allow-raw" => asked.allow_raw = true,
            "--prelude" => {
                // Its file is the word after it, and it must have one.
                at += 1;
                args.get(at)?;
            }
            word if word.starts_with("--") => return None,
            word => asked.books.push(word),
        }
        at += 1;
    }
    if asked.books.is_empty() {
        return None;
    }
    Some(asked)
}

/// A prelude file read, or the exit code to end with.
pub(super) fn read_prelude(path: &str) -> Result<String, ExitCode> {
    if !is_file(path) {
        return Err(refuse_missing("vla-file-not-found", path));
    }
    read_text(path).map_err(|e| {
        eprintln!("frazaro: {e}");
        ExitCode::from(2)
    })
}

/// A phrasebook file read and passed through the door's two gates, a
/// required capability and SEC.2's consent for a `(raw ...)` form, as
/// `load` and `prove` pass it; or the exit code to end with.
pub(super) fn read_book(path: &str, allow_raw: bool) -> Result<String, ExitCode> {
    if !is_file(path) {
        return Err(refuse_missing("english-vocab-file-not-found", path));
    }
    let text = read_text(path).map_err(|e| {
        eprintln!("frazaro: {e}");
        ExitCode::from(2)
    })?;
    if let Err(refusal) = frazaro_core::api::vocab_gate(&text, path, allow_raw) {
        eprintln!("{refusal}");
        return Err(ExitCode::from(1));
    }
    Ok(text)
}

/// `frazaro audit-phrasebook <phrasebook.vla> [<phrasebook.vla> ...]
/// [--prelude <prelude.vla>] [--allow-raw]`: the phrasebooks load in the
/// order given, as `EnglishAuditPhrasebook` loads its paths, and the whole
/// is audited: each line after `AUDIT: `, then `CLEAN` or `DEFECTS n`, exit
/// 0 or 1. `english.vla` with no such file beside the caller is the one
/// inside the door, so an organization's phrasebook is audited over the
/// shipped base as `audit-phrasebook english.vla phrasebook.vla`. A load
/// that refuses (a failing proof, a duplicate unmarked, a malformed rule)
/// prints the refusal and exits 1 with no verdict line.
///
/// `frazaro audit-phrasebook <folder>`: the folder's `distro.vla` read as
/// `prove <folder>` reads it, the base phrasebook audited alone, then the
/// overlay and each dialect over the base, one line a book (`<name>:
/// CLEAN`, `<name> over <base>: DEFECTS n`, the lines a book adds printed
/// before its line), a library listed and not audited, and the last line
/// the total.
pub fn audit_phrasebook(args: &[String]) -> ExitCode {
    let Some(asked) = asked(args) else {
        eprintln!("{USAGE_LINES}");
        return ExitCode::from(2);
    };
    if std::path::Path::new(asked.books[0]).is_dir() {
        if asked.books.len() != 1 {
            eprintln!("{USAGE_LINES}");
            return ExitCode::from(2);
        }
        return audit_distro(asked.books[0], asked.prelude, asked.allow_raw);
    }
    let prelude = match asked.prelude {
        Some(path) => match read_prelude(path) {
            Ok(p) => p,
            Err(code) => return code,
        },
        None => BUILT_IN_PRELUDE.to_string(),
    };
    let mut books: Vec<(String, String)> = Vec::with_capacity(asked.books.len());
    for book in &asked.books {
        if !is_file(book) && *book == "english.vla" {
            books.push((
                BUILT_IN_ENGLISH_NAME.to_string(),
                BUILT_IN_ENGLISH.to_string(),
            ));
            continue;
        }
        match read_book(book, asked.allow_raw) {
            Ok(text) => books.push((book.to_string(), text)),
            Err(code) => return code,
        }
    }
    let chain: Vec<(&str, &str)> = books
        .iter()
        .map(|(name, text)| (name.as_str(), text.as_str()))
        .collect();
    match audit_chain(&prelude, &chain) {
        Ok(lines) => {
            print_lines(&lines);
            println!("{}", verdict(lines.len()));
            if lines.is_empty() {
                ExitCode::SUCCESS
            } else {
                ExitCode::from(1)
            }
        }
        Err(refusal) => {
            eprintln!("{refusal}");
            ExitCode::from(1)
        }
    }
}

fn audit_distro(folder: &str, prelude: Option<&str>, allow_raw: bool) -> ExitCode {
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
    let prelude_path = match prelude {
        Some(p) => p.to_string(),
        None => dir.join(&distro.prelude).to_string_lossy().into_owned(),
    };
    let prelude = match read_prelude(&prelude_path) {
        Ok(p) => p,
        Err(code) => return code,
    };
    let path_of = |b: &frazaro_core::distro::Book| dir.join(&b.path).to_string_lossy().into_owned();
    let base_name = distro.base.name.as_str();
    let base_text = match read_book(&path_of(&distro.base), allow_raw) {
        Ok(t) => t,
        Err(code) => return code,
    };
    let base_lines = match audit_chain(&prelude, &[(base_name, &base_text)]) {
        Ok(lines) => lines,
        Err(refusal) => {
            eprintln!("{refusal}");
            return ExitCode::from(1);
        }
    };
    print_lines(&base_lines);
    println!("{base_name}: {}", verdict(base_lines.len()));
    let mut total = base_lines.len();
    for book in distro.overlay.iter().chain(distro.dialects.iter()) {
        let text = match read_book(&path_of(book), allow_raw) {
            Ok(t) => t,
            Err(code) => return code,
        };
        let whole = match audit_chain(
            &prelude,
            &[(base_name, &base_text), (book.name.as_str(), &text)],
        ) {
            Ok(lines) => lines,
            Err(refusal) => {
                eprintln!("{refusal}");
                return ExitCode::from(1);
            }
        };
        let its_own = added(whole, &base_lines);
        print_lines(&its_own);
        println!("{} over {base_name}: {}", book.name, verdict(its_own.len()));
        total += its_own.len();
    }
    for lib in &distro.libraries {
        println!("{}: a library of macros, not audited", lib.name);
    }
    println!("{}", verdict(total));
    if total == 0 {
        ExitCode::SUCCESS
    } else {
        ExitCode::from(1)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn args(words: &[&str]) -> Vec<String> {
        words.iter().map(|w| w.to_string()).collect()
    }

    /// A rule that reads a cell, standing after its twin that reads a range:
    /// the range's slot takes every cell, so the second can never fire.
    const TURNED: &str = "(english-vla \"zap [range] {r:range}\" (debug-print (range {r})))\n\
                          (english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))";

    #[test]
    fn the_phrasebook_inside_the_door_audits_clean() {
        let lines = audit_chain(
            BUILT_IN_PRELUDE,
            &[(BUILT_IN_ENGLISH_NAME, BUILT_IN_ENGLISH)],
        )
        .unwrap();
        assert!(lines.is_empty(), "{lines:#?}");
        assert_eq!(verdict(lines.len()), "CLEAN");
    }

    #[test]
    fn a_phrasebook_over_the_one_inside_the_door_answers_for_its_rules() {
        // An organization's file after the shipped base: its dead rule is a
        // line, which names the rule that takes its sentence and that rule's
        // file.
        let lines = audit_chain(
            BUILT_IN_PRELUDE,
            &[
                (BUILT_IN_ENGLISH_NAME, BUILT_IN_ENGLISH),
                ("phrasebook.vla", TURNED),
            ],
        )
        .unwrap();
        assert_eq!(
            lines,
            ["pattern 'zap [cell] {r:cell}': its own shape 'zap|{cell}' (synthesized sentence: \"zap \"x\".\") is claimed by an earlier rule, 'zap [range] {r:range}' [from phrasebook.vla] - this rule can never fire for that shape"]
        );
        assert_eq!(verdict(lines.len()), "DEFECTS 1");
        // A rule of its own that an earlier rule takes whole, here one of the
        // eleven the engine holds before any phrasebook.
        let shadowed = "(english-vla \"show cell in column {c:column} row {n:expr}\" (debug-print (cells {n} {c})))";
        let lines = audit_chain(
            BUILT_IN_PRELUDE,
            &[
                (BUILT_IN_ENGLISH_NAME, BUILT_IN_ENGLISH),
                ("phrasebook.vla", shadowed),
            ],
        )
        .unwrap();
        assert_eq!(lines.len(), 1, "{lines:#?}");
        assert!(
            lines[0].contains("is claimed by an earlier rule, 'show {e:expr}' [from (built-in)]"),
            "{}",
            lines[0]
        );
    }

    #[test]
    fn a_load_that_refuses_is_a_refusal_and_no_report() {
        let unproven = "(english-vla \"zap {n:expr}\" (debug-print {n}))\n\
                        (test-success \"Zap 5.\" \"(debug-print 6)\")";
        let refusal = audit_chain(BUILT_IN_PRELUDE, &[("phrasebook.vla", unproven)]).unwrap_err();
        assert!(refusal.text.contains("Zap 5."), "{}", refusal.text);
    }

    #[test]
    fn a_book_answers_for_the_lines_it_adds() {
        let line = |s: &str| s.to_string();
        let base = [line("a"), line("b")];
        // The base's lines are said under the base, each taken away once.
        assert_eq!(added(vec![line("a"), line("b"), line("c")], &base), ["c"]);
        assert_eq!(
            added(vec![line("b"), line("a")], &base),
            Vec::<String>::new()
        );
        assert_eq!(added(vec![line("a"), line("a"), line("b")], &base), ["a"]);
        // A line the base had alone and the chain has no longer adds nothing.
        assert_eq!(added(vec![line("c")], &base), ["c"]);
        assert_eq!(added(vec![line("c")], &[]), ["c"]);
    }

    #[test]
    fn the_words_given_are_books_and_two_options() {
        let given = args(&[
            "english.vla",
            "ours.vla",
            "--allow-raw",
            "--prelude",
            "p.vla",
        ]);
        let read = asked(&given).unwrap();
        assert_eq!(read.books, ["english.vla", "ours.vla"]);
        assert_eq!(read.prelude, Some("p.vla"));
        assert!(read.allow_raw);
        let given = args(&["distros/english"]);
        let read = asked(&given).unwrap();
        assert_eq!(read.books, ["distros/english"]);
        assert_eq!(read.prelude, None);
        assert!(!read.allow_raw);
        // No book, an option this version does not know, and --prelude with
        // no file after it are each a usage error.
        assert!(asked(&args(&[])).is_none());
        assert!(asked(&args(&["--allow-raw"])).is_none());
        assert!(asked(&args(&["ours.vla", "--counts"])).is_none());
        assert!(asked(&args(&["ours.vla", "--prelude"])).is_none());
    }
}
