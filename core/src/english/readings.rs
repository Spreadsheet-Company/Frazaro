//! What changed in a phrasebook: every sentence two phrasebooks can be
//! asked, read by both, and each one they read differently. The port's own;
//! the reference has no such comparison.
//!
//! A proof holds one sentence to one translation. It does not say which
//! rule read the sentence, and it says nothing of the sentences nobody
//! wrote a proof for, which a rule widened, added or moved may now read
//! otherwise, or no longer read. So the sentences asked here are made, as
//! the audit makes them (`audit.rs`): every shape each rule can present
//! (`Rule::sigs`), once with each reference a name in quotes and once with
//! each a bare token of its own shape, and beside them every proof's
//! sentence, a refusal's proof among them. Those of both phrasebooks are
//! asked of both.
//!
//! A sentence is read as a proof's is (`translate_proof_sentence`), alone,
//! by a parser of its own, so that no sentence's reading leans on the one
//! asked before it. What it wrote is compared as a proof compares it, white
//! space normalized, and a rule is known by its pattern as written. A
//! sentence is one of four things when its two readings differ:
//!
//! - `changed`: both read it and write different VLA, the one that harms;
//! - `lost`: the first read it and the second refuses it;
//! - `moved`: both write the same, by another rule, while the rule that
//!   read it still stands in the second phrasebook. A rule written again
//!   in other words has not moved; one that lost a sentence to another has,
//!   which is how a rule starts to be the audit's line;
//! - `gained`: the first refused it and the second reads it, which a
//!   release makes permanent (SD-4).
//!
//! Each is one row in the door's notation, the kind, the sentence and the
//! two sides, `(read "<the rule's pattern>" <what it wrote>)`, `engine` in
//! the pattern's place where a form of the engine's own read it, or
//! `(refused <the refusal's id>)`; the rows by kind in the order above,
//! and in each kind in the order asked, which never changes.
//!
//! One thing here the reference has too: the readings of one phrasebook,
//! every sentence it offers with what is made of it, a row a sentence,
//! `(asked "<the sentence>" <its side>)`, in the order asked
//! (`english_readings_report`, VBA `EnglishReadingsInto`). The reference
//! writes them of the phrasebook the repository ships, in Excel
//! (`VlaWriteReadingsGolden`, VLA_Tests.bas), to
//! `scripts/polyglotta/english_readings.txt`, and a test below holds this
//! matcher to that file: the two engines on every sentence the rules can
//! make, where a proof holds them on the sentences somebody wrote. It holds
//! what the comparison above cannot, since there one engine reads both
//! sides. So the sentences, their order and the row are written twice, here
//! and in VLA_SentenceEngine.bas, and a change to one is a change to both.

use std::collections::HashSet;

use crate::intrinsics::fold;
use crate::messages::Refusal;

use super::audit::signature_to_sentence;
use super::coverage::read_as_a_proof;
use super::grammar::{Grammar, ProofMode};
use super::matcher::{vla_string_lit, Parser};
use super::stmt::normalize_ws;

/// A chain of phrasebooks, each a name and its text, loaded in order into a
/// fresh grammar to be compared. A failing proof is kept and the load goes
/// on (`Grammar::proof_failures`): a phrasebook written for another engine
/// is compared all the same, which is when a comparison is wanted most.
pub fn load_chain(prelude: &str, chain: &[(&str, &str)]) -> Result<Grammar, Refusal> {
    let mut g = Grammar::new(prelude);
    g.set_proof_mode(ProofMode::Collect);
    for (source_name, text) in chain {
        g.load_vocabulary_text(text, source_name)?;
    }
    Ok(g)
}

/// Every sentence a grammar offers to be asked, each once by its fold, in
/// an order that is the grammar's own: rule by rule and shape by shape, the
/// sentence with each reference in quotes and then the one with bare
/// tokens, then the proofs' sentences in the order they were loaded.
pub fn sentences(g: &Grammar) -> Vec<String> {
    let mut seen: HashSet<String> = HashSet::new();
    let mut all: Vec<String> = Vec::new();
    let mut offer = |sentence: String| {
        if seen.insert(fold(&sentence)) {
            all.push(sentence);
        }
    };
    for rule in g.rules() {
        for sig in &rule.sigs {
            offer(signature_to_sentence(sig, false));
            offer(signature_to_sentence(sig, true));
        }
    }
    for proof in g.proofs() {
        offer(proof.sentence.clone());
    }
    all
}

/// What a grammar makes of one sentence.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum Side {
    /// It was read: by the rule of this pattern, or by a form of the
    /// engine's own where there is none, and this is the VLA written, its
    /// white space normalized.
    Read { rule: Option<String>, wrote: String },
    /// It was refused, by the refusal of this id.
    Refused { id: String },
}

/// One sentence read by a grammar, alone: a parser of its own, so that the
/// names and lookups an earlier sentence declared are no part of it.
pub fn reading(g: &Grammar, sentence: &str) -> Side {
    let mut parser = Parser::new(g);
    match read_as_a_proof(&mut parser, sentence) {
        Ok((idx, wrote)) => Side::Read {
            rule: idx.checked_sub(1).map(|at| g.rules()[at].text.clone()),
            wrote: normalize_ws(&wrote),
        },
        Err(refusal) => Side::Refused { id: refusal.id },
    }
}

/// How two readings of a sentence differ.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub enum Kind {
    Changed,
    Lost,
    Moved,
    Gained,
}

impl Kind {
    /// The row's head.
    pub fn word(self) -> &'static str {
        match self {
            Kind::Changed => "changed",
            Kind::Lost => "lost",
            Kind::Moved => "moved",
            Kind::Gained => "gained",
        }
    }
}

/// One sentence the two phrasebooks read differently.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Change {
    pub kind: Kind,
    pub sentence: String,
    pub was: Side,
    pub is: Side,
}

/// How two readings differ, or nothing where they are one: both refused,
/// or both read and write the same by a rule that is the same or was
/// written again.
fn kind_of(was: &Side, is: &Side, stands: &HashSet<&str>) -> Option<Kind> {
    match (was, is) {
        (Side::Refused { .. }, Side::Refused { .. }) => None,
        (Side::Read { .. }, Side::Refused { .. }) => Some(Kind::Lost),
        (Side::Refused { .. }, Side::Read { .. }) => Some(Kind::Gained),
        (
            Side::Read {
                rule: old_rule,
                wrote: old_wrote,
            },
            Side::Read {
                rule: new_rule,
                wrote: new_wrote,
            },
        ) => {
            if old_wrote != new_wrote {
                Some(Kind::Changed)
            } else if old_rule != new_rule
                && old_rule.as_deref().is_some_and(|r| stands.contains(r))
            {
                Some(Kind::Moved)
            } else {
                None
            }
        }
    }
}

/// What a comparison found.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Comparison {
    /// The sentences asked of both.
    pub asked: usize,
    /// The sentences read differently, by kind and then in the order asked.
    pub changes: Vec<Change>,
}

impl Comparison {
    /// How many sentences differ in one way.
    pub fn count(&self, kind: Kind) -> usize {
        self.changes.iter().filter(|c| c.kind == kind).count()
    }

    /// The counts on one line, for `--counts`.
    pub fn line(&self) -> String {
        format!(
            "changed {} lost {} moved {} gained {} asked {}",
            self.count(Kind::Changed),
            self.count(Kind::Lost),
            self.count(Kind::Moved),
            self.count(Kind::Gained),
            self.asked
        )
    }
}

/// Two grammars compared: the second's sentences and then the first's that
/// it does not make, each read by both.
pub fn compare(old: &Grammar, new: &Grammar) -> Comparison {
    let mut seen: HashSet<String> = HashSet::new();
    let mut asked: Vec<String> = Vec::new();
    for sentence in sentences(new).into_iter().chain(sentences(old)) {
        if seen.insert(fold(&sentence)) {
            asked.push(sentence);
        }
    }
    let stands: HashSet<&str> = new.rules().iter().map(|r| r.text.as_str()).collect();
    let mut changes: Vec<Change> = Vec::new();
    for sentence in &asked {
        let was = reading(old, sentence);
        let is = reading(new, sentence);
        if let Some(kind) = kind_of(&was, &is, &stands) {
            changes.push(Change {
                kind,
                sentence: sentence.clone(),
                was,
                is,
            });
        }
    }
    // A stable sort: in each kind, the order asked.
    changes.sort_by_key(|c| c.kind);
    Comparison {
        asked: asked.len(),
        changes,
    }
}

fn side_text(side: &Side) -> String {
    match side {
        Side::Read {
            rule: Some(pattern),
            wrote,
        } => format!("(read {} {wrote})", vla_string_lit(pattern)),
        Side::Read { rule: None, wrote } => format!("(read engine {wrote})"),
        Side::Refused { id } => format!("(refused {id})"),
    }
}

/// One change as the door prints it: a form on a line.
pub fn line(change: &Change) -> String {
    format!(
        "({} {} {} {})",
        change.kind.word(),
        vla_string_lit(&change.sentence),
        side_text(&change.was),
        side_text(&change.is)
    )
}

// ---- one phrasebook's readings, as the reference writes them ------------------

/// One sentence and what a grammar makes of it, a form on a line: the
/// sentence, then its side as a row of a comparison says it.
pub fn asked_line(sentence: &str, side: &Side) -> String {
    format!("(asked {} {})", vla_string_lit(sentence), side_text(side))
}

/// The readings of a grammar as it stands loaded: every sentence it offers
/// ([`sentences`]), each read alone ([`reading`]), a row a sentence in the
/// order asked, the rows parted as the reference parts its lines.
pub fn readings_report(g: &Grammar) -> String {
    sentences(g)
        .iter()
        .map(|sentence| asked_line(sentence, &reading(g, sentence)))
        .collect::<Vec<String>>()
        .join("\r\n")
}

/// VBA `EnglishReadingsInto`: one phrasebook loaded into a fresh grammar
/// under the name given, and its readings. A failing proof refuses the
/// load, and there are no readings of a phrasebook that does not load.
pub fn english_readings_report(
    prelude: &str,
    text: &str,
    source_name: &str,
) -> Result<String, Refusal> {
    let mut g = Grammar::new(prelude);
    g.load_vocabulary_text(text, source_name)?;
    Ok(readings_report(&g))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::reader::read_forms;

    const PRELUDE: &str = include_str!("../../../scripts/prelude.vla");
    const ENGLISH: &str = include_str!("../../../scripts/polyglotta/english.vla");
    const ESPANOL: &str = include_str!("../../../scripts/polyglotta/espanol.vla");

    fn compared(old: &str, new: &str) -> Comparison {
        let old = load_chain(PRELUDE, &[("old.vla", old)]).unwrap();
        let new = load_chain(PRELUDE, &[("new.vla", new)]).unwrap();
        compare(&old, &new)
    }

    fn rows(found: &Comparison) -> Vec<String> {
        found.changes.iter().map(line).collect()
    }

    const ZAP_CELL: &str = "(english-vla \"zap cell {r:cell}\" (debug-print (range {r})))";

    #[test]
    fn a_phrasebook_and_itself_read_every_sentence_alike() {
        let english = load_chain(PRELUDE, &[("english.vla", ENGLISH)]).unwrap();
        let found = compare(&english, &english);
        assert!(found.changes.is_empty(), "{:?}", rows(&found));
        // Every shape of every rule twice and every proof, less the
        // sentences two of them make alike.
        let shapes: usize = english.rules().iter().map(|r| r.sigs.len()).sum();
        assert!(
            found.asked > shapes,
            "{} asked of {shapes} shapes",
            found.asked
        );
        assert_eq!(found.asked, sentences(&english).len());
    }

    #[test]
    fn a_rule_widened_gains_its_new_sentences_and_keeps_its_old() {
        // The word cell made optional: the sentence without it is new, and
        // the sentence with it is the rule's still, which was written again
        // and has not moved.
        let found = compared(
            ZAP_CELL,
            "(english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))",
        );
        assert_eq!(
            rows(&found),
            [
                "(gained \"zap \\\"x\\\".\" (refused english-parse-error) (read \"zap [cell] {r:cell}\" (debug-print (range \"x\"))))",
                "(gained \"zap a1.\" (refused english-parse-error) (read \"zap [cell] {r:cell}\" (debug-print (range \"a1\"))))",
            ]
        );
        assert_eq!(found.line(), "changed 0 lost 0 moved 0 gained 2 asked 15");
    }

    #[test]
    fn a_rule_narrowed_loses_what_it_read() {
        let found = compared(
            "(english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))",
            ZAP_CELL,
        );
        assert_eq!(
            rows(&found),
            [
                "(lost \"zap \\\"x\\\".\" (read \"zap [cell] {r:cell}\" (debug-print (range \"x\"))) (refused english-parse-error))",
                "(lost \"zap a1.\" (read \"zap [cell] {r:cell}\" (debug-print (range \"a1\"))) (refused english-parse-error))",
            ]
        );
    }

    #[test]
    fn a_template_written_again_changes_what_its_sentences_write() {
        let found = compared(
            ZAP_CELL,
            "(english-vla \"zap cell {r:cell}\" (msgbox (range {r})))",
        );
        assert_eq!(
            rows(&found),
            [
                "(changed \"zap cell \\\"x\\\".\" (read \"zap cell {r:cell}\" (debug-print (range \"x\"))) (read \"zap cell {r:cell}\" (msgbox (range \"x\"))))",
                "(changed \"zap cell a1.\" (read \"zap cell {r:cell}\" (debug-print (range \"a1\"))) (read \"zap cell {r:cell}\" (msgbox (range \"a1\"))))",
            ]
        );
    }

    #[test]
    fn a_rule_that_loses_a_sentence_to_another_has_moved() {
        // The audit's own case, a sentence at a time. A rule that reads a
        // range is put in before the rule that reads a cell, and takes the
        // cell said without its word: the same VLA, by another rule, the
        // cell's rule standing where it stood. The range's own sentences
        // are gained, and the cell's with its word are its own still.
        let found = compared(
            "(english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))",
            "(english-vla \"zap [range] {r:range}\" (debug-print (range {r})))\n\
             (english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))",
        );
        assert_eq!(
            rows(&found),
            [
                "(moved \"zap \\\"x\\\".\" (read \"zap [cell] {r:cell}\" (debug-print (range \"x\"))) (read \"zap [range] {r:range}\" (debug-print (range \"x\"))))",
                "(moved \"zap a1.\" (read \"zap [cell] {r:cell}\" (debug-print (range \"a1\"))) (read \"zap [range] {r:range}\" (debug-print (range \"a1\"))))",
                "(gained \"zap a1:b2.\" (refused english-parse-error) (read \"zap [range] {r:range}\" (debug-print (range \"a1:b2\"))))",
                "(gained \"zap range \\\"x\\\".\" (refused english-parse-error) (read \"zap [range] {r:range}\" (debug-print (range \"x\"))))",
                "(gained \"zap range a1:b2.\" (refused english-parse-error) (read \"zap [range] {r:range}\" (debug-print (range \"a1:b2\"))))",
            ]
        );
    }

    #[test]
    fn a_proof_s_sentence_is_asked_beside_the_shapes() {
        // No shape of the rule makes a sentence about cell C7; its proof
        // does, and a refusal's proof is a sentence too.
        let old = "(english-vla \"zap cell {r:cell}\" (debug-print (range {r})))\n\
                   (test-success \"Zap cell C7.\" (debug-print (range \"c7\")))\n\
                   (test-fail \"Zap everything.\" \"Don't understand\")";
        let new = "(english-vla \"zap cell {r:cell}\" (msgbox (range {r})))\n\
                   (english-vla \"zap everything\" (msgbox \"all\"))";
        let found = compared(old, new);
        let all = rows(&found);
        assert!(
            all.contains(&"(changed \"Zap cell C7.\" (read \"zap cell {r:cell}\" (debug-print (range \"c7\"))) (read \"zap cell {r:cell}\" (msgbox (range \"c7\"))))".to_string()),
            "{all:?}"
        );
        // The second phrasebook's own shape makes the sentence first, so it
        // is asked in that spelling, once.
        assert!(
            all.contains(&"(gained \"zap everything.\" (refused english-parse-error) (read \"zap everything\" (msgbox \"all\")))".to_string()),
            "{all:?}"
        );
        assert_eq!(
            all.iter()
                .filter(|r| r.to_lowercase().contains("zap everything."))
                .count(),
            1
        );
    }

    #[test]
    fn a_form_of_the_engine_s_own_is_a_reader_with_no_rule() {
        let old = "(test-fail \"Zap everything.\" \"Don't understand\")";
        let new = "(test-success \"Create a number called total.\" (dim total Double))";
        let old = load_chain(PRELUDE, &[("old.vla", old)]).unwrap();
        let new = load_chain(PRELUDE, &[("new.vla", new)]).unwrap();
        assert_eq!(
            reading(&new, "Create a number called total."),
            Side::Read {
                rule: None,
                wrote: "(dim total Double)".to_string()
            }
        );
        // Both read it alike, so it is no row; its line is shown here by
        // a change made of it.
        assert!(compare(&old, &new).changes.is_empty());
        let shown = Change {
            kind: Kind::Gained,
            sentence: "Create a number called total.".to_string(),
            was: Side::Refused {
                id: "english-parse-error".to_string(),
            },
            is: reading(&new, "Create a number called total."),
        };
        assert_eq!(
            line(&shown),
            "(gained \"Create a number called total.\" (refused english-parse-error) (read engine (dim total Double)))"
        );
    }

    #[test]
    fn a_sentence_is_read_alone_whatever_was_asked_before_it() {
        // One parser for a whole walk keeps the names a sentence declared;
        // a reading here has a parser of its own, so the order asked is no
        // part of an answer.
        let english = load_chain(PRELUDE, &[("english.vla", ENGLISH)]).unwrap();
        let all = sentences(&english);
        let forward: Vec<Side> = all.iter().map(|s| reading(&english, s)).collect();
        let backward: Vec<Side> = all.iter().rev().map(|s| reading(&english, s)).collect();
        assert!(forward.iter().eq(backward.iter().rev()));
    }

    #[test]
    fn a_phrasebook_whose_proof_fails_is_compared_all_the_same() {
        let text = "(english-vla \"zap cell {r:cell}\" (debug-print (range {r})))\n\
                    (test-success \"Zap cell C7.\" (msgbox 1))";
        let g = load_chain(PRELUDE, &[("old.vla", text)]).unwrap();
        assert_eq!(g.proof_failures().len(), 1);
        assert_eq!(g.rule_count() - g.prelude_count(), 1);
        // A phrasebook that is no phrasebook is refused, as any load is.
        assert!(load_chain(PRELUDE, &[("old.vla", "(english-vla \"zap\")")]).is_err());
    }

    #[test]
    fn every_row_is_one_form_of_the_door_s_notation() {
        // The Spanish overlay over the base against the base alone: what
        // the overlay adds, each row read back by the reader as one form of
        // four items, its head the kind.
        let base = load_chain(PRELUDE, &[("english.vla", ENGLISH)]).unwrap();
        let over = load_chain(
            PRELUDE,
            &[("english.vla", ENGLISH), ("espanol.vla", ESPANOL)],
        )
        .unwrap();
        let found = compare(&base, &over);
        assert!(found.count(Kind::Gained) > 0);
        for change in &found.changes {
            let row = line(change);
            assert!(!row.contains('\n') && !row.contains('\r'), "{row}");
            let forms = read_forms(&row).unwrap_or_else(|e| panic!("{row}: {}", e.text));
            assert_eq!(forms.len(), 1, "{row}");
            assert!(
                row.starts_with(&format!("({} \"", change.kind.word())),
                "{row}"
            );
        }
        // An overlay adds: nothing the base read is lost to it or changed.
        assert_eq!(found.count(Kind::Lost), 0, "{:?}", rows(&found));
        assert_eq!(found.count(Kind::Changed), 0, "{:?}", rows(&found));
    }

    // ---- one phrasebook's readings, and the reference's writing of them --------

    /// The engine's own rules make sentences too, and they are asked first.
    /// A phrasebook's rows are the ones after them.
    fn rows_after_the_engine_s_own(text: &str) -> Vec<String> {
        let own = english_readings_report(PRELUDE, "", "nothing.vla").unwrap();
        let all = english_readings_report(PRELUDE, text, "zap.vla").unwrap();
        let own: Vec<&str> = own.split("\r\n").collect();
        let all: Vec<&str> = all.split("\r\n").collect();
        assert_eq!(&all[..own.len()], &own[..], "the engine's own rows lead");
        all[own.len()..].iter().map(|row| row.to_string()).collect()
    }

    #[test]
    fn a_phrasebook_s_readings_are_its_sentences_in_the_order_asked() {
        // A rule's shapes in its own order, the shape without its optional
        // word first (`ExpandedSignatures`), each in quotes and then bare,
        // and then the proofs' sentences, a refusal's among them. The
        // proof's sentence about C7 is no shape's; the refusal's is asked
        // once and refused.
        let text = "(english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))\n\
                    (test-success \"Zap cell C7.\" (debug-print (range \"c7\")))\n\
                    (test-fail \"Zap everything.\" \"I expected a cell\")";
        assert_eq!(
            rows_after_the_engine_s_own(text),
            [
                "(asked \"zap \\\"x\\\".\" (read \"zap [cell] {r:cell}\" (debug-print (range \"x\"))))",
                "(asked \"zap a1.\" (read \"zap [cell] {r:cell}\" (debug-print (range \"a1\"))))",
                "(asked \"zap cell \\\"x\\\".\" (read \"zap [cell] {r:cell}\" (debug-print (range \"x\"))))",
                "(asked \"zap cell a1.\" (read \"zap [cell] {r:cell}\" (debug-print (range \"a1\"))))",
                "(asked \"Zap cell C7.\" (read \"zap [cell] {r:cell}\" (debug-print (range \"c7\"))))",
                "(asked \"Zap everything.\" (refused english-parse-error))",
            ]
        );
        // A phrasebook whose proof fails has no readings.
        let failing = "(english-vla \"zap cell {r:cell}\" (debug-print (range {r})))\n\
                       (test-success \"Zap cell C7.\" (msgbox 1))";
        assert!(english_readings_report(PRELUDE, failing, "zap.vla").is_err());
    }

    #[test]
    fn a_sentence_of_the_engine_s_own_is_a_row_with_no_rule() {
        let text = "(test-success \"Create a number called total.\" (dim total Double))";
        assert_eq!(
            rows_after_the_engine_s_own(text),
            ["(asked \"Create a number called total.\" (read engine (dim total Double)))"]
        );
    }

    /// `scripts/polyglotta/english_readings.txt`: the reference's readings
    /// of the phrasebook the repository ships, written in Excel by
    /// `VlaWriteReadingsGolden` (VLA_Tests.bas).
    const READINGS: &str = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../scripts/polyglotta/english_readings.txt"
    );

    /// A text's lines as a golden is compared: parted at a line feed, the
    /// breaks at its end dropped.
    fn lines_of(text: &str) -> Vec<String> {
        text.replace("\r\n", "\n")
            .trim_end_matches('\n')
            .split('\n')
            .map(str::to_string)
            .collect()
    }

    /// Up to six of some lines, each under its place in its file.
    fn shown(lines: &[(usize, &String)]) -> String {
        lines
            .iter()
            .take(6)
            .map(|(at, line)| format!("    line {}: {line}\n", at + 1))
            .collect()
    }

    #[test]
    fn the_readings_golden_is_reproduced() {
        let here = english_readings_report(PRELUDE, ENGLISH, "english.vla")
            .unwrap_or_else(|e| panic!("english.vla does not load: {}", e.text));
        // This matcher's own readings, written where they are asked for:
        // what the reference is expected to write, until it has written it.
        if let Some(out) = std::env::var_os("FRAZARO_READINGS_OUT") {
            std::fs::write(&out, format!("{here}\r\n")).expect("the readings are written");
        }
        let held = std::fs::read_to_string(READINGS).unwrap_or_else(|_| {
            panic!("{READINGS} is not there: ? VlaWriteReadingsGolden() in Excel writes it")
        });
        let (excel, here) = (lines_of(&held), lines_of(&here));
        if excel == here {
            return;
        }
        let in_excel: HashSet<&String> = excel.iter().collect();
        let in_here: HashSet<&String> = here.iter().collect();
        let only_excel: Vec<(usize, &String)> = excel
            .iter()
            .enumerate()
            .filter(|(_, line)| !in_here.contains(line))
            .collect();
        let only_here: Vec<(usize, &String)> = here
            .iter()
            .enumerate()
            .filter(|(_, line)| !in_excel.contains(line))
            .collect();
        let order = match excel.iter().zip(&here).position(|(a, b)| a != b) {
            Some(at) => format!("the two part at line {}", at + 1),
            None => "one is the other's beginning".to_string(),
        };
        panic!(
            "scripts/polyglotta/english_readings.txt is not this matcher's reading of english.vla: \
             {} lines there and {} here, {order}.\n  \
             {} lines the file holds and this matcher does not write:\n{}  \
             {} lines this matcher writes and the file does not hold:\n{}\
             The file is the reference's writing. Where the phrasebook or a rule of the engine \
             changed, the reference writes it again, ? VlaWriteReadingsGolden() in Excel; and \
             FRAZARO_READINGS_OUT=<file> writes this matcher's reading to compare with it.",
            excel.len(),
            here.len(),
            only_excel.len(),
            shown(&only_excel),
            only_here.len(),
            shown(&only_here)
        );
    }

    #[test]
    fn the_readings_of_english_vla_are_a_row_a_sentence() {
        let mut english = Grammar::new(PRELUDE);
        english
            .load_vocabulary_text(ENGLISH, "english.vla")
            .unwrap_or_else(|e| panic!("english.vla does not load: {}", e.text));
        let asked = sentences(&english);
        let report = readings_report(&english);
        let rows: Vec<&str> = report.split("\r\n").collect();
        assert_eq!(rows.len(), asked.len());
        let (mut by_a_rule, mut by_the_engine, mut refused) = (0usize, 0usize, 0usize);
        for (row, sentence) in rows.iter().zip(&asked) {
            // A row is a line, one form of three items, and says its
            // sentence as it was asked.
            assert!(!row.contains('\n') && !row.contains('\r'), "{row}");
            assert!(
                row.starts_with(&format!("(asked {} (", vla_string_lit(sentence))),
                "{row}"
            );
            let forms = read_forms(row).unwrap_or_else(|e| panic!("{row}: {}", e.text));
            assert_eq!(forms.len(), 1, "{row}");
            match reading(&english, sentence) {
                Side::Read { rule: Some(_), .. } => by_a_rule += 1,
                Side::Read { rule: None, .. } => by_the_engine += 1,
                Side::Refused { .. } => refused += 1,
            }
        }
        // The floor: the sentences english.vla offered when the golden was
        // first written, 2026-12-28, which a phrasebook only adds to. Every
        // kind of row is among them.
        assert!(asked.len() >= READINGS_FLOOR, "{} sentences", asked.len());
        assert!(
            by_a_rule > 0 && by_the_engine > 0 && refused > 0,
            "{by_a_rule} read by a rule, {by_the_engine} by the engine's own forms, {refused} refused"
        );
        // And the golden is no shorter than what is asked, so a file cut
        // short is not passed by a matcher that asks less.
        let held =
            std::fs::read_to_string(READINGS).unwrap_or_else(|_| panic!("{READINGS} is not there"));
        assert!(lines_of(&held).len() >= READINGS_FLOOR);
    }

    /// The fewest rows the readings of english.vla may hold.
    const READINGS_FLOOR: usize = 3_300;
}
