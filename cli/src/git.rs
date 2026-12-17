//! What git asks of the door (PORT.19, slice 1): `frazaro diff --git`, which
//! git calls with its own arguments after the word, and the rows every file's
//! answer has beside the comparison's own.
//!
//! Git's arguments are its documented ones (gitattributes, "Defining an
//! external diff driver"): the path, then for each version a file to read, the
//! id of its contents and its mode, a version that is not there the null file
//! with `.` for both; where the path was renamed, the new path and a note
//! after them; and where a merge left it unsettled, the path alone.
//!
//! The answer is rows, and git is never answered by failing: an exit that is
//! not 0 ends git's whole command, every other file's answer with it, so a
//! workbook that does not read is a row that says so. The door reads the two
//! files it is given and never runs git. `SD-13`: files in, text out.

use std::io::Write;

use frazaro_core::reflect::diff::{self, Change, ChangeSink, DiffStats};
use frazaro_core::reflect::print::{one_line, quoted};

/// One version of a file, as git gives it.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Version<'a> {
    /// Where its contents can be read: a copy git made, or the file itself.
    pub file: &'a str,
    /// The id of its contents, all zeros for a file not committed.
    pub id: &'a str,
    /// Whether the path stands in this version at all.
    pub stands: bool,
}

/// What git asked.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Asked<'a> {
    /// A path a merge left unsettled: there are no two versions to compare.
    Unmerged { path: &'a str },
    Change {
        /// The path as the new version has it.
        path: &'a str,
        /// The path as the old version had it, where it was renamed.
        was: Option<&'a str>,
        old: Version<'a>,
        new: Version<'a>,
    },
}

/// Git's arguments read, `None` where they are not git's.
pub fn asked(args: &[String]) -> Option<Asked<'_>> {
    let at = |i: usize| args[i].as_str();
    // The mode is what says that a version is not there: the null file has
    // another name on each system.
    let version = |i: usize| Version {
        file: at(i),
        id: at(i + 1),
        stands: at(i + 2) != ".",
    };
    match args.len() {
        1 => Some(Asked::Unmerged { path: at(0) }),
        7 => Some(Asked::Change {
            path: at(0),
            was: None,
            old: version(1),
            new: version(4),
        }),
        8 | 9 => Some(Asked::Change {
            path: at(7),
            was: Some(at(0)),
            old: version(1),
            new: version(4),
        }),
        _ => None,
    }
}

/// The comparison's rows, one a line whatever a text in them holds.
struct Rows<'w>(&'w mut dyn Write);

impl Rows<'_> {
    fn put(&mut self, row: &str) {
        let _ = writeln!(self.0, "{}", one_line(row));
    }
}

impl ChangeSink for Rows<'_> {
    fn change(&mut self, change: &Change<'_>) {
        self.put(&diff::line(change));
    }
}

/// The answer, to `out`: the file's row and then what changed in it.
pub fn answer(asked: &Asked<'_>, by_address: bool, out: &mut dyn Write) {
    let mut rows = Rows(out);
    let (path, was, old, new) = match *asked {
        Asked::Unmerged { path } => {
            rows.put(&format!("(file-unmerged {})", quoted(path)));
            return;
        }
        Asked::Change {
            path,
            was,
            old,
            new,
        } => (path, was, old, new),
    };
    rows.put(&format!(
        "(file {} {} {})",
        quoted(path),
        quoted(old.id),
        quoted(new.id)
    ));
    if let Some(was) = was {
        rows.put(&format!("(file-renamed {} {})", quoted(was), quoted(path)));
    }
    match (old.stands, new.stands) {
        (false, false) => return,
        (false, true) => return rows.put("(workbook-added)"),
        (true, false) => return rows.put("(workbook-removed)"),
        (true, true) => {}
    }
    let refused = |words: &str| format!("(refused {} {})", quoted(path), quoted(words));
    let mut held: Vec<Vec<u8>> = Vec::new();
    for v in [&old, &new] {
        match std::fs::read(v.file) {
            Ok(bytes) => held.push(bytes),
            Err(e) => return rows.put(&refused(&format!("{path} could not be read: {e}"))),
        }
    }
    if held[0] == held[1] {
        return;
    }
    // Each version is called by the path and which it is: the file git gave
    // is a copy whose name says nothing.
    let mut opened = Vec::new();
    for (bytes, which) in held.iter().zip(["the old", "the new"]) {
        match frazaro_core::reflect::open(bytes, &format!("{which} {path}")) {
            Ok(package) => opened.push(package),
            Err(refusal) => rows.put(&refused(&refusal.text)),
        }
    }
    let [old, new] = &opened[..] else {
        return;
    };
    let compare = if by_address {
        diff::diff_by_address
    } else {
        diff::diff
    };
    match compare(old.as_ref(), new.as_ref(), &mut rows) {
        Ok(stats) => {
            if stats == only_compared(&stats) {
                rows.put(&format!("(changed-elsewhere {})", quoted(path)));
            }
        }
        Err(refusal) => rows.put(&refused(&refusal.text)),
    }
}

/// The counts of a comparison that found nothing: the two files differ, and
/// in something no row says, a color, a column's width, a macro.
fn only_compared(stats: &DiffStats) -> DiffStats {
    DiffStats {
        compared: stats.compared,
        ..DiffStats::default()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const FIXTURES: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../scripts/reflect/");

    fn args(words: &[&str]) -> Vec<String> {
        words.iter().map(|w| w.to_string()).collect()
    }

    fn said(words: &[&str]) -> Vec<String> {
        let args = args(words);
        let mut out = Vec::new();
        answer(&asked(&args).unwrap(), false, &mut out);
        let text = String::from_utf8(out).unwrap();
        text.lines().map(str::to_string).collect()
    }

    #[test]
    fn gits_arguments_are_read_by_their_number() {
        let change = args(&["a.xlsx", "o", "1a", "100644", "n", "2b", "100644"]);
        assert_eq!(
            asked(&change),
            Some(Asked::Change {
                path: "a.xlsx",
                was: None,
                old: Version {
                    file: "o",
                    id: "1a",
                    stands: true
                },
                new: Version {
                    file: "n",
                    id: "2b",
                    stands: true
                },
            })
        );
        let renamed = args(&[
            "a.xlsx", "o", "1a", "100644", "n", "2b", "100644", "b.xlsx", "rename",
        ]);
        let Some(Asked::Change { path, was, .. }) = asked(&renamed) else {
            panic!("a rename is a change");
        };
        assert_eq!((path, was), ("b.xlsx", Some("a.xlsx")));
        assert_eq!(
            asked(&args(&["a.xlsx"])),
            Some(Asked::Unmerged { path: "a.xlsx" })
        );
        for n in [0, 2, 6, 10] {
            assert_eq!(asked(&args(&vec!["x"; n])), None);
        }
    }

    #[test]
    fn a_version_that_is_not_there_is_one_row() {
        assert_eq!(
            said(&["a.xlsx", "nul", ".", ".", "n", "2b", "100644"]),
            ["(file \"a.xlsx\" \".\" \"2b\")", "(workbook-added)"]
        );
        assert_eq!(
            said(&["a.xlsx", "o", "1a", "100644", "/dev/null", ".", "."]),
            ["(file \"a.xlsx\" \"1a\" \".\")", "(workbook-removed)"]
        );
        assert_eq!(said(&["a.xlsx"]), ["(file-unmerged \"a.xlsx\")"]);
    }

    /// The package of the repository has the fixtures; the crate's own from
    /// crates.io does not, and these two stand down there.
    fn fixture(name: &str) -> Option<String> {
        let path = format!("{FIXTURES}{name}");
        std::path::Path::new(&path).is_file().then_some(path)
    }

    #[test]
    fn a_change_is_the_files_row_and_the_comparisons() {
        let (Some(old), Some(new)) = (fixture("fixture.xlsx"), fixture("changed.xlsx")) else {
            return;
        };
        let rows = said(&["close.xlsx", &old, "1a", "100644", &new, "2b", "100644"]);
        assert_eq!(rows[0], "(file \"close.xlsx\" \"1a\" \"2b\")");
        assert_eq!(rows[1], "(sheet-removed \"Secret\" very-hidden)");
        assert!(rows.contains(&"(changed \"Model!B1\" 1200 1300)".to_string()));
        // A rename of the same contents says its name and nothing more.
        assert_eq!(
            said(&["a.xlsx", &old, "1a", "100644", &old, "1a", "100644", "b.xlsx", "r"]),
            [
                "(file \"b.xlsx\" \"1a\" \"1a\")",
                "(file-renamed \"a.xlsx\" \"b.xlsx\")"
            ]
        );
    }

    #[test]
    fn a_file_that_does_not_read_is_a_row_that_says_which() {
        let Some(good) = fixture("fixture.xlsx") else {
            return;
        };
        let bad = concat!(env!("CARGO_MANIFEST_DIR"), "/Cargo.toml");
        let rows = said(&["locked.xlsx", bad, "1a", "100644", &good, "2b", "100644"]);
        assert_eq!(rows.len(), 2);
        assert!(
            rows[1].starts_with("(refused \"locked.xlsx\" \"the old locked.xlsx is not a workbook"),
            "{}",
            rows[1]
        );
        let rows = said(&["x.xlsx", "no such file", "1a", "100644", &good, "2b", "1"]);
        assert!(
            rows[1].starts_with("(refused \"x.xlsx\" \"x.xlsx could not be read"),
            "{}",
            rows[1]
        );
    }
}
