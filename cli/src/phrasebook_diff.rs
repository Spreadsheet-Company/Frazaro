//! What changed in a phrasebook, at the door: `frazaro diff-phrasebook`.
//!
//! Two phrasebooks are loaded, each over the same books where `--over`
//! names any, and every sentence either can be asked is read by both: each
//! shape of each rule, made a sentence as the audit makes one, and each
//! proof's sentence. A sentence the two read differently is one row. The
//! comparison is the core's (`frazaro_core::english::readings`); the door
//! reads the files and prints.
//!
//! A proof holds the sentences somebody wrote down. This asks the rest: a
//! rule widened, put in or moved may read a sentence no proof names, and
//! write something else for it, or stop reading it.

use std::io::Write;
use std::process::ExitCode;

use frazaro_core::english::readings::{self, Comparison};
use frazaro_core::english::Grammar;

use super::phrasebook::{read_book, read_prelude};
use super::{is_file, ms_since, BUILT_IN_ENGLISH, BUILT_IN_ENGLISH_NAME, BUILT_IN_PRELUDE};

const USAGE_LINES: &str = "\
usage: frazaro diff-phrasebook <old.vla> <new.vla> [--over <base.vla> ...] [--prelude <prelude.vla>] [--allow-raw] [--counts]
       frazaro diff-phrasebook <new.vla> [--over <base.vla> ...] [--prelude <prelude.vla>] [--allow-raw] [--counts]";

/// What the command was given: one phrasebook or two, the books both stand
/// over, and the options; a word this version does not know is a usage
/// error, never passed over.
#[derive(Debug, Default, PartialEq, Eq)]
struct Asked<'a> {
    books: Vec<&'a str>,
    over: Vec<&'a str>,
    prelude: Option<&'a str>,
    allow_raw: bool,
    counts: bool,
}

fn asked(args: &[String]) -> Option<Asked<'_>> {
    let mut asked = Asked::default();
    let mut at = 0;
    while at < args.len() {
        match args[at].as_str() {
            "--allow-raw" => asked.allow_raw = true,
            "--counts" => asked.counts = true,
            // Each takes the word after it, and must have one.
            "--over" => {
                at += 1;
                asked.over.push(args.get(at)?);
            }
            "--prelude" => {
                at += 1;
                if asked.prelude.replace(args.get(at)?).is_some() {
                    return None;
                }
            }
            word if word.starts_with("--") => return None,
            word => asked.books.push(word),
        }
        at += 1;
    }
    if asked.books.is_empty() || asked.books.len() > 2 {
        return None;
    }
    Some(asked)
}

/// The two chains to load, each book a name: the books both stand over,
/// then the first phrasebook on one side and the second on the other. With
/// one phrasebook named, the first side is what stands under it alone.
fn sides<'a>(asked: &Asked<'a>) -> (Vec<&'a str>, Vec<&'a str>) {
    let mut old = asked.over.clone();
    let mut new = asked.over.clone();
    if asked.books.len() == 2 {
        old.push(asked.books[0]);
    }
    new.push(asked.books[asked.books.len() - 1]);
    (old, new)
}

/// The rows of a comparison, a form a line, as the command prints them.
pub fn rows(found: &Comparison) -> Vec<String> {
    found.changes.iter().map(readings::line).collect()
}

/// One note for each book some of whose proofs fail under this door: the
/// comparison is made all the same, and `prove` says which.
fn failing_proofs(grammar: &Grammar) -> Vec<String> {
    let mut by_book: Vec<(String, usize)> = Vec::new();
    for failure in grammar.proof_failures() {
        match by_book
            .iter_mut()
            .find(|(name, _)| *name == failure.proof.source)
        {
            Some((_, count)) => *count += 1,
            None => by_book.push((failure.proof.source.clone(), 1)),
        }
    }
    by_book
        .into_iter()
        .map(|(name, count)| {
            format!(
                "frazaro: {name}: {count} of its proofs {} under this door, and it is compared all the same; frazaro prove says which",
                if count == 1 { "fails" } else { "fail" }
            )
        })
        .collect()
}

/// `frazaro diff-phrasebook <old.vla> <new.vla> [--over <base.vla> ...]
/// [--prelude <prelude.vla>] [--allow-raw] [--counts]`: both phrasebooks
/// load, each over the books `--over` names in the order given, and every
/// sentence either makes is read by both; a sentence read differently is
/// one row, `(changed ...)`, `(lost ...)`, `(moved ...)` or `(gained ...)`,
/// the sentence and its two sides. With one phrasebook named, the first
/// side is the books it stands over alone, so the rows are what it adds to
/// them and takes from them. `english.vla` with no such file beside the
/// caller is the one inside the door. With `--counts`, one line of counts
/// and times. Exit 0 whenever the comparison ran: the rows are the answer.
/// A phrasebook that does not load is a refusal, exit 1; a failing proof is
/// a note on stderr and stops nothing.
pub fn diff_phrasebook(args: &[String]) -> ExitCode {
    let Some(asked) = asked(args) else {
        eprintln!("{USAGE_LINES}");
        return ExitCode::from(2);
    };
    let prelude = match asked.prelude {
        Some(path) => match read_prelude(path) {
            Ok(p) => p,
            Err(code) => return code,
        },
        None => BUILT_IN_PRELUDE.to_string(),
    };
    let started = std::time::Instant::now();
    let (old_names, new_names) = sides(&asked);
    let mut loaded: Vec<Grammar> = Vec::with_capacity(2);
    for names in [&old_names, &new_names] {
        let mut books: Vec<(String, String)> = Vec::with_capacity(names.len());
        for name in names {
            if !is_file(name) && *name == "english.vla" {
                books.push((
                    BUILT_IN_ENGLISH_NAME.to_string(),
                    BUILT_IN_ENGLISH.to_string(),
                ));
                continue;
            }
            match read_book(name, asked.allow_raw) {
                Ok(text) => books.push((name.to_string(), text)),
                Err(code) => return code,
            }
        }
        let chain: Vec<(&str, &str)> = books
            .iter()
            .map(|(name, text)| (name.as_str(), text.as_str()))
            .collect();
        match readings::load_chain(&prelude, &chain) {
            Ok(grammar) => loaded.push(grammar),
            Err(refusal) => {
                eprintln!("{refusal}");
                return ExitCode::from(1);
            }
        }
    }
    let (old, new) = (&loaded[0], &loaded[1]);
    // A book both sides stand over fails alike on both: said once.
    let mut notes = failing_proofs(old);
    for note in failing_proofs(new) {
        if !notes.contains(&note) {
            notes.push(note);
        }
    }
    for note in &notes {
        eprintln!("{note}");
    }
    let load_ms = ms_since(started);
    let started = std::time::Instant::now();
    let found = readings::compare(old, new);
    if asked.counts {
        println!(
            "diff-phrasebook: {} loaded {load_ms:.1} ms compared {:.1} ms",
            found.line(),
            ms_since(started)
        );
        return ExitCode::SUCCESS;
    }
    let mut out = std::io::BufWriter::new(std::io::stdout().lock());
    for row in rows(&found) {
        let _ = writeln!(out, "{row}");
    }
    if out.flush().is_err() {
        return ExitCode::from(2);
    }
    ExitCode::SUCCESS
}

#[cfg(test)]
mod tests {
    use super::*;

    fn args(words: &[&str]) -> Vec<String> {
        words.iter().map(|w| w.to_string()).collect()
    }

    #[test]
    fn the_words_given_are_one_phrasebook_or_two_and_what_they_stand_over() {
        let given = args(&[
            "old.vla",
            "new.vla",
            "--over",
            "english.vla",
            "--over",
            "house.vla",
            "--counts",
            "--allow-raw",
            "--prelude",
            "p.vla",
        ]);
        let read = asked(&given).unwrap();
        assert_eq!(read.books, ["old.vla", "new.vla"]);
        assert_eq!(read.over, ["english.vla", "house.vla"]);
        assert_eq!(read.prelude, Some("p.vla"));
        assert!(read.allow_raw && read.counts);
        assert_eq!(
            sides(&read),
            (
                vec!["english.vla", "house.vla", "old.vla"],
                vec!["english.vla", "house.vla", "new.vla"]
            )
        );
        // One phrasebook: the first side is what it stands over, alone.
        let given = args(&["ours.vla", "--over", "english.vla"]);
        let read = asked(&given).unwrap();
        assert_eq!(
            sides(&read),
            (vec!["english.vla"], vec!["english.vla", "ours.vla"])
        );
        let given = args(&["ours.vla"]);
        assert_eq!(sides(&asked(&given).unwrap()), (vec![], vec!["ours.vla"]));
        // No phrasebook, three, an option this version does not know, an
        // option with no word after it, and a second prelude are each a
        // usage error.
        assert!(asked(&args(&[])).is_none());
        assert!(asked(&args(&["--counts"])).is_none());
        assert!(asked(&args(&["a.vla", "b.vla", "c.vla"])).is_none());
        assert!(asked(&args(&["a.vla", "--by-address"])).is_none());
        assert!(asked(&args(&["a.vla", "--over"])).is_none());
        assert!(asked(&args(&["a.vla", "--prelude"])).is_none());
        assert!(asked(&args(&[
            "a.vla",
            "--prelude",
            "p.vla",
            "--prelude",
            "q.vla"
        ]))
        .is_none());
    }

    #[test]
    fn the_phrasebook_inside_the_door_and_itself_have_no_row() {
        let english = [(BUILT_IN_ENGLISH_NAME, BUILT_IN_ENGLISH)];
        let old = readings::load_chain(BUILT_IN_PRELUDE, &english).unwrap();
        let new = readings::load_chain(BUILT_IN_PRELUDE, &english).unwrap();
        let found = readings::compare(&old, &new);
        assert!(rows(&found).is_empty(), "{:#?}", rows(&found));
        assert!(failing_proofs(&old).is_empty());
    }

    #[test]
    fn a_phrasebook_over_the_one_inside_the_door_is_what_it_adds_and_takes() {
        // An organization's rule put over the shipped base, against the
        // base alone, as `diff-phrasebook ours.vla --over english.vla` asks:
        // its four sentences are gained, and nothing the base read is
        // touched.
        let ours = "(english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))";
        let english = [(BUILT_IN_ENGLISH_NAME, BUILT_IN_ENGLISH)];
        let old = readings::load_chain(BUILT_IN_PRELUDE, &english).unwrap();
        let new = readings::load_chain(
            BUILT_IN_PRELUDE,
            &[
                (BUILT_IN_ENGLISH_NAME, BUILT_IN_ENGLISH),
                ("ours.vla", ours),
            ],
        )
        .unwrap();
        let found = readings::compare(&old, &new);
        assert_eq!(
            rows(&found),
            [
                "(gained \"zap \\\"x\\\".\" (refused english-parse-error) (read \"zap [cell] {r:cell}\" (debug-print (range \"x\"))))",
                "(gained \"zap a1.\" (refused english-parse-error) (read \"zap [cell] {r:cell}\" (debug-print (range \"a1\"))))",
                "(gained \"zap cell \\\"x\\\".\" (refused english-parse-error) (read \"zap [cell] {r:cell}\" (debug-print (range \"x\"))))",
                "(gained \"zap cell a1.\" (refused english-parse-error) (read \"zap [cell] {r:cell}\" (debug-print (range \"a1\"))))",
            ]
        );
    }

    #[test]
    fn a_book_whose_proofs_fail_is_noted_once_by_its_name() {
        let text = "(english-vla \"zap cell {r:cell}\" (debug-print (range {r})))\n\
                    (test-success \"Zap cell C7.\" (msgbox 1))\n\
                    (test-success \"Zap cell C8.\" (msgbox 2))";
        let g = readings::load_chain(BUILT_IN_PRELUDE, &[("old.vla", text)]).unwrap();
        assert_eq!(
            failing_proofs(&g),
            ["frazaro: old.vla: 2 of its proofs fail under this door, and it is compared all the same; frazaro prove says which"]
        );
    }
}
