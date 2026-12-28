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
//!
//! And it is how a release is held to the one before it (SD-4: a shipped
//! spelling keeps its meaning; `tools/spellings_kept.ps1` is the release
//! script's use of it). `--kept` makes the answer an exit code, 1 where a
//! sentence is `changed` or `lost`. The older side may be a whole chain of
//! its own, `--old-over` and `--old-prelude` naming what the older
//! phrasebook stood over then, where a base has changed under a dialect. And
//! it may be no phrasebook at all but a record, `--readings`, a file of
//! readings written when the older phrasebook was current, by whatever
//! engine read it then: the add-in's `english_readings.txt` as a release's
//! tag holds it. A record shows what an engine's change did to a sentence,
//! which two phrasebooks read by one door cannot.

use std::io::Write;
use std::process::ExitCode;

use frazaro_core::english::readings::{self, Comparison, Kind, Side};
use frazaro_core::english::Grammar;

use super::phrasebook::{read_book, read_prelude};
use super::{
    is_file, ms_since, read_text, refuse_missing, BUILT_IN_ENGLISH, BUILT_IN_ENGLISH_NAME,
    BUILT_IN_PRELUDE,
};

const USAGE_LINES: &str = "\
usage: frazaro diff-phrasebook <old.vla> <new.vla> [--over <base.vla> ...] [--old-over <base.vla> ...] [--prelude <prelude.vla>] [--old-prelude <prelude.vla>] [--allow-raw] [--counts] [--kept]
       frazaro diff-phrasebook <new.vla> [--over <base.vla> ...] [--prelude <prelude.vla>] [--allow-raw] [--counts] [--kept]
       frazaro diff-phrasebook <new.vla> --readings <old_readings.txt> [--over <base.vla> ...] [--prelude <prelude.vla>] [--allow-raw] [--counts] [--kept]";

/// What the command was given: one phrasebook or two, the books both stand
/// over, what the older side is where it is not that, and the options; a
/// word this version does not know is a usage error, never passed over.
#[derive(Debug, Default, PartialEq, Eq)]
struct Asked<'a> {
    books: Vec<&'a str>,
    over: Vec<&'a str>,
    /// The books the older phrasebook stands over, where they are not
    /// `over`'s: its base as it was then.
    old_over: Vec<&'a str>,
    prelude: Option<&'a str>,
    /// The prelude the older side is read under, where it is not the
    /// newer side's.
    old_prelude: Option<&'a str>,
    /// The older side as a file of readings, in the place of a phrasebook.
    readings: Option<&'a str>,
    allow_raw: bool,
    counts: bool,
    kept: bool,
}

/// An option's one word, the word after it, which it must have; said twice
/// is a usage error.
fn once<'a>(held: &mut Option<&'a str>, args: &'a [String], at: usize) -> Option<()> {
    held.replace(args.get(at)?).is_none().then_some(())
}

fn asked(args: &[String]) -> Option<Asked<'_>> {
    let mut asked = Asked::default();
    let mut at = 0;
    while at < args.len() {
        match args[at].as_str() {
            "--allow-raw" => asked.allow_raw = true,
            "--counts" => asked.counts = true,
            "--kept" => asked.kept = true,
            // Each takes the word after it, and must have one.
            "--over" => {
                at += 1;
                asked.over.push(args.get(at)?);
            }
            "--old-over" => {
                at += 1;
                asked.old_over.push(args.get(at)?);
            }
            "--prelude" => {
                at += 1;
                once(&mut asked.prelude, args, at)?;
            }
            "--old-prelude" => {
                at += 1;
                once(&mut asked.old_prelude, args, at)?;
            }
            "--readings" => {
                at += 1;
                once(&mut asked.readings, args, at)?;
            }
            word if word.starts_with("--") => return None,
            word => asked.books.push(word),
        }
        at += 1;
    }
    let older_named = !asked.old_over.is_empty() || asked.old_prelude.is_some();
    let named = asked.books.len();
    let fits = match (asked.readings.is_some(), older_named) {
        // A record stands in the older phrasebook's place: one is named.
        (true, false) => named == 1,
        // And a record is read under no prelude and stands over no book.
        (true, true) => false,
        // An older side of its own is the first of two phrasebooks'.
        (false, true) => named == 2,
        (false, false) => named == 1 || named == 2,
    };
    fits.then_some(asked)
}

/// The two chains to load, each book a name: the books both stand over,
/// then the first phrasebook on one side and the second on the other. With
/// one phrasebook named, the first side is what stands under it alone.
/// Where `--old-over` names any book, the first phrasebook stands over
/// those and not over `--over`'s.
fn sides<'a>(asked: &Asked<'a>) -> (Vec<&'a str>, Vec<&'a str>) {
    let mut old = if asked.old_over.is_empty() {
        asked.over.clone()
    } else {
        asked.old_over.clone()
    };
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

/// One side's chain loaded, each book a name, under a prelude; or the exit
/// code to end with. `english.vla` with no such file beside the caller is
/// the one inside the door.
fn loaded(names: &[&str], prelude: &str, allow_raw: bool) -> Result<Grammar, ExitCode> {
    let mut books: Vec<(String, String)> = Vec::with_capacity(names.len());
    for name in names {
        if !is_file(name) && *name == "english.vla" {
            books.push((
                BUILT_IN_ENGLISH_NAME.to_string(),
                BUILT_IN_ENGLISH.to_string(),
            ));
            continue;
        }
        books.push((name.to_string(), read_book(name, allow_raw)?));
    }
    let chain: Vec<(&str, &str)> = books
        .iter()
        .map(|(name, text)| (name.as_str(), text.as_str()))
        .collect();
    readings::load_chain(prelude, &chain).map_err(|refusal| {
        eprintln!("{refusal}");
        ExitCode::from(1)
    })
}

/// The older side of a comparison: a phrasebook's chain loaded, or a file
/// of readings written when it was current.
enum Older {
    Chain(Box<Grammar>),
    Record(Vec<(String, Side)>),
}

/// What a file of readings says is wrong with it: the line that is no
/// reading, by its number, and its first characters.
fn no_reading(path: &str, text: &str, line: usize) -> String {
    let held = text.split('\n').nth(line - 1).unwrap_or("");
    let shown: String = held.trim_end_matches('\r').chars().take(60).collect();
    format!(
        "frazaro: {path}: line {line} is no reading as frazaro writes one, (asked \"<sentence>\" (read ...)) or (asked \"<sentence>\" (refused <id>)): {shown}"
    )
}

/// A file of readings read, a row a sentence and its side; or the exit code
/// to end with. A file that is not there is the catalogue's refusal, exit
/// 1; one that cannot be read, or that holds a line that is no reading,
/// exit 2.
fn read_record(path: &str) -> Result<Vec<(String, Side)>, ExitCode> {
    if !is_file(path) {
        return Err(refuse_missing("vla-file-not-found", path));
    }
    let text = read_text(path).map_err(|e| {
        eprintln!("frazaro: {e}");
        ExitCode::from(2)
    })?;
    readings::recorded(&text).map_err(|line| {
        eprintln!("{}", no_reading(path, &text, line));
        ExitCode::from(2)
    })
}

/// What `--kept` says where a sentence is not kept, the two counts that
/// are the reason; nothing where every sentence asked keeps its meaning.
fn not_kept(found: &Comparison) -> Option<String> {
    if found.kept() {
        return None;
    }
    let (changed, lost) = (found.count(Kind::Changed), found.count(Kind::Lost));
    Some(format!(
        "frazaro: {} of the {} sentences asked {} read differently or refused now: {changed} changed and {lost} lost",
        changed + lost,
        found.asked,
        if changed + lost == 1 { "is" } else { "are" }
    ))
}

/// `frazaro diff-phrasebook <old.vla> <new.vla> [--over <base.vla> ...]
/// [--old-over <base.vla> ...] [--prelude <prelude.vla>] [--old-prelude
/// <prelude.vla>] [--allow-raw] [--counts] [--kept]`: both phrasebooks
/// load, each over the books `--over` names in the order given, and every
/// sentence either makes is read by both; a sentence read differently is
/// one row, `(changed ...)`, `(lost ...)`, `(moved ...)` or `(gained ...)`,
/// the sentence and its two sides. With one phrasebook named, the first
/// side is the books it stands over alone, so the rows are what it adds to
/// them and takes from them. `english.vla` with no such file beside the
/// caller is the one inside the door. Where the older phrasebook stood
/// over other books than the newer does, or under another prelude,
/// `--old-over` and `--old-prelude` name them, and each side is its own
/// whole chain. With `--readings <old_readings.txt>` and one phrasebook,
/// the older side is that file, a row a sentence as `asked_line` writes
/// one: each sentence it holds is read by the phrasebook, and no other
/// sentence is asked. With `--counts`, one line of counts and times. Exit 0
/// whenever the comparison ran: the rows are the answer; with `--kept`,
/// exit 1 where a sentence is `changed` or `lost`, the two counts said on
/// stderr after the rows. A phrasebook that does not load is a refusal,
/// exit 1; a failing proof is a note on stderr and stops nothing.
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
    let old_prelude = match asked.old_prelude {
        Some(path) => match read_prelude(path) {
            Ok(p) => p,
            Err(code) => return code,
        },
        None => prelude.clone(),
    };
    let started = std::time::Instant::now();
    let (old_names, new_names) = sides(&asked);
    let older = match asked.readings {
        Some(path) => match read_record(path) {
            Ok(record) => Older::Record(record),
            Err(code) => return code,
        },
        None => match loaded(&old_names, &old_prelude, asked.allow_raw) {
            Ok(grammar) => Older::Chain(Box::new(grammar)),
            Err(code) => return code,
        },
    };
    let new = match loaded(&new_names, &prelude, asked.allow_raw) {
        Ok(grammar) => grammar,
        Err(code) => return code,
    };
    // A book both sides stand over fails alike on both: said once.
    let mut notes = match &older {
        Older::Chain(old) => failing_proofs(old),
        Older::Record(_) => Vec::new(),
    };
    for note in failing_proofs(&new) {
        if !notes.contains(&note) {
            notes.push(note);
        }
    }
    for note in &notes {
        eprintln!("{note}");
    }
    let load_ms = ms_since(started);
    let started = std::time::Instant::now();
    let found = match &older {
        Older::Record(record) => readings::compare_recorded(record, &new),
        Older::Chain(old) => readings::compare(old, &new),
    };
    if asked.counts {
        println!(
            "diff-phrasebook: {} loaded {load_ms:.1} ms compared {:.1} ms",
            found.line(),
            ms_since(started)
        );
    } else {
        let mut out = std::io::BufWriter::new(std::io::stdout().lock());
        for row in rows(&found) {
            let _ = writeln!(out, "{row}");
        }
        if out.flush().is_err() {
            return ExitCode::from(2);
        }
    }
    match not_kept(&found).filter(|_| asked.kept) {
        Some(why) => {
            eprintln!("{why}");
            ExitCode::from(1)
        }
        None => ExitCode::SUCCESS,
    }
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
    fn the_older_side_may_be_a_chain_of_its_own_or_a_record() {
        // A dialect at a release against the dialect today, each over the
        // base of its own day and under its own prelude.
        let given = args(&[
            "then/dansk.vla",
            "dansk.vla",
            "--old-over",
            "then/english.vla",
            "--over",
            "english.vla",
            "--old-prelude",
            "then/prelude.vla",
            "--kept",
        ]);
        let read = asked(&given).unwrap();
        assert_eq!(read.old_prelude, Some("then/prelude.vla"));
        assert_eq!(read.prelude, None);
        assert!(read.kept && !read.counts);
        assert_eq!(
            sides(&read),
            (
                vec!["then/english.vla", "then/dansk.vla"],
                vec!["english.vla", "dansk.vla"]
            )
        );
        // The older side's own words are the first of two phrasebooks':
        // with one named there is no older phrasebook.
        assert!(asked(&args(&["a.vla", "--old-over", "b.vla"])).is_none());
        assert!(asked(&args(&["a.vla", "--old-prelude", "p.vla"])).is_none());
        assert!(asked(&args(&["a.vla", "b.vla", "--old-over"])).is_none());
        assert!(asked(&args(&[
            "a.vla",
            "b.vla",
            "--old-prelude",
            "p.vla",
            "--old-prelude",
            "q.vla"
        ]))
        .is_none());
        // A record in the older phrasebook's place: one phrasebook named,
        // the books it stands over, and nothing of an older side's own.
        let given = args(&[
            "ours.vla",
            "--readings",
            "ours_readings.txt",
            "--over",
            "english.vla",
            "--counts",
        ]);
        let read = asked(&given).unwrap();
        assert_eq!(read.readings, Some("ours_readings.txt"));
        assert_eq!(sides(&read).1, ["english.vla", "ours.vla"]);
        assert!(asked(&args(&["a.vla", "b.vla", "--readings", "r.txt"])).is_none());
        assert!(asked(&args(&["--readings", "r.txt"])).is_none());
        assert!(asked(&args(&["a.vla", "--readings"])).is_none());
        assert!(asked(&args(&[
            "a.vla",
            "--readings",
            "r.txt",
            "--readings",
            "s.txt"
        ]))
        .is_none());
        assert!(asked(&args(&[
            "a.vla",
            "--readings",
            "r.txt",
            "--old-over",
            "b.vla"
        ]))
        .is_none());
        assert!(asked(&args(&[
            "a.vla",
            "--readings",
            "r.txt",
            "--old-prelude",
            "p.vla"
        ]))
        .is_none());
    }

    #[test]
    fn kept_is_said_only_where_a_sentence_is_changed_or_lost() {
        let zap = "(english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))";
        let narrowed = "(english-vla \"zap cell {r:cell}\" (msgbox (range {r})))";
        let old = readings::load_chain(BUILT_IN_PRELUDE, &[("old.vla", zap)]).unwrap();
        let new = readings::load_chain(BUILT_IN_PRELUDE, &[("new.vla", narrowed)]).unwrap();
        // Two sentences with the word cell write a message box now, and
        // the two without it are refused.
        let found = readings::compare(&old, &new);
        assert_eq!(
            not_kept(&found).unwrap(),
            "frazaro: 4 of the 15 sentences asked are read differently or refused now: 2 changed and 2 lost"
        );
        // Turned round, the same four rows are gained and changed: a
        // sentence gained had no meaning to keep, and the two changed are
        // said.
        let found = readings::compare(&new, &old);
        assert_eq!(
            not_kept(&found).unwrap(),
            "frazaro: 2 of the 15 sentences asked are read differently or refused now: 2 changed and 0 lost"
        );
        assert_eq!(not_kept(&readings::compare(&old, &old)), None);
        // One sentence is one sentence. The older side here is a record of
        // one row, which this door reads otherwise.
        let record = readings::recorded(
            "(asked \"zap cell a1.\" (read \"zap cell {r:cell}\" (debug-print (range \"a1\"))))",
        )
        .unwrap();
        let found = readings::compare_recorded(&record, &new);
        assert_eq!(
            not_kept(&found).unwrap(),
            "frazaro: 1 of the 1 sentences asked is read differently or refused now: 1 changed and 0 lost"
        );
        // A record of what the phrasebook reads is kept by it.
        let own = readings::recorded(&readings::readings_report(&new)).unwrap();
        assert_eq!(not_kept(&readings::compare_recorded(&own, &new)), None);
    }

    #[test]
    fn a_line_that_is_no_reading_is_said_by_its_number_and_its_start() {
        let text = "(asked \"zap a1.\" (refused english-parse-error))\r\n\
                    (changed \"zap a1.\" (refused a) (refused b))\r\n";
        assert_eq!(readings::recorded(text), Err(2));
        assert_eq!(
            no_reading("then.txt", text, 2),
            "frazaro: then.txt: line 2 is no reading as frazaro writes one, (asked \"<sentence>\" (read ...)) or (asked \"<sentence>\" (refused <id>)): (changed \"zap a1.\" (refused a) (refused b))"
        );
        // A long line is shown by its first sixty characters.
        let long = format!("(asked {}", "x".repeat(200));
        let said = no_reading("then.txt", &long, 1);
        assert!(
            said.ends_with(&format!(": (asked {}", "x".repeat(53))),
            "{said}"
        );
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
