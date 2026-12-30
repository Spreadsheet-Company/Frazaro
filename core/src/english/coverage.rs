//! Phrasebook Test Coverage: VLA_SentenceEngine.bas's
//! `EnglishRuleCoverageReport` (AS.1), written again over the port's
//! matcher. It answers which rules of a phrasebook no proof fires, and
//! which only one does.
//!
//! A proof is counted for the rule that read its sentence, and never for
//! the rule it stands under in the file: `RunVocabTest` translates the
//! sentence and counts `mLastRuleIdx`, the rule the matcher took, which
//! here is `last_rule_idx` after `translate_proof_sentence`. So a rule whose
//! own proof an earlier rule reads, writing the same VLA, shows no proof at
//! all, where a count by position in the file shows one
//! (`tools/check_rule_coverage.ps1`, which says so of itself). A proof the
//! engine's own forms read, `If`, `Repeat` or `Create`, with no rule inside
//! it, is counted for none; one with a rule inside is counted for the last
//! rule the matcher took.
//!
//! The reference counts inside the load. Here the load is left as it is and
//! each book's proofs are asked again when the book has loaded, of the
//! grammar they were proven in, which is the same count: a later book's
//! rules and aliases are no part of an earlier book's proofs. One thing is
//! this file's own, a chain of books, which the reference never reports: a
//! rule a later book writes again over an earlier book's is counted from
//! that book's proofs on, the earlier proofs having fired the rule it
//! replaced.
//!
//! The report is the reference's, word for word, and for the phrasebook
//! the repository ships it is held to the reference's own export of it,
//! `scripts/polyglotta/english_coverage.txt`, while that export is of the
//! phrasebook as it stands: the one place a file Excel wrote says which
//! rule each proof fires, and this matcher is held to it.

use crate::messages::Refusal;

use super::grammar::{Grammar, ProofKind};
use super::matcher::Parser;

/// One sentence through a grammar as a proof's sentence goes
/// (`RunVocabTest`'s translation): the rule that read it, by its 1-based
/// index, 0 where a form of the engine's own read it and no rule did, and
/// the VLA it wrote; or the refusal.
pub(super) fn read_as_a_proof(
    parser: &mut Parser,
    sentence: &str,
) -> Result<(usize, String), Refusal> {
    let wrote = parser.translate_proof_sentence(sentence)?;
    Ok((parser.last_rule_idx, wrote))
}

/// `mRuleTestCounts`, `mTestsRun` and `mFailsRun`: what the proofs of the
/// books loaded so far fired.
#[derive(Clone, Debug, Default)]
pub struct Firings {
    /// The test-success proofs that fired each rule, by its index less one.
    counts: Vec<u64>,
    tests: u64,
    fails: u64,
}

impl Firings {
    /// The test-success proofs that fired a rule, by its 1-based index.
    pub fn of_rule(&self, idx: usize) -> u64 {
        match idx.checked_sub(1) {
            Some(at) => self.counts.get(at).copied().unwrap_or(0),
            None => 0,
        }
    }

    /// The test-success proofs counted.
    pub fn tests(&self) -> u64 {
        self.tests
    }

    /// The test-fail proofs counted, which belong to no rule.
    pub fn fails(&self) -> u64 {
        self.fails
    }

    /// The test-success proofs that fired a rule, a built-in rule or a
    /// phrasebook's.
    pub fn fired(&self) -> u64 {
        self.counts.iter().sum()
    }

    /// VBA `BumpRuleTestCount`.
    fn bump(&mut self, idx: usize) {
        if self.counts.len() < idx {
            self.counts.resize(idx, 0);
        }
        self.counts[idx - 1] += 1;
    }

    fn restart(&mut self, idx: usize) {
        if let Some(count) = self.counts.get_mut(idx - 1) {
            *count = 0;
        }
    }
}

/// One book loaded into a grammar, and its proofs counted for the rules
/// they fire: the load as `load_vocabulary_text` makes it, then each proof
/// the load collected asked again of the grammar as it stands, which is the
/// grammar the load proved it in.
pub fn load_counting(
    g: &mut Grammar,
    text: &str,
    source_name: &str,
    firings: &mut Firings,
) -> Result<(), Refusal> {
    let proofs_before = g.proofs().len();
    let sources_before: Vec<String> = g.rules().iter().map(|r| r.source.clone()).collect();
    g.load_vocabulary_text(text, source_name)?;
    // A rule written again in its place (`english-vla-override`) says so in
    // its source: what fired the rule it replaced is not its own.
    for (at, was) in sources_before.iter().enumerate() {
        if g.rules()[at].source != *was {
            firings.restart(at + 1);
        }
    }
    let mut parser = Parser::new(g);
    for proof in &g.proofs()[proofs_before..] {
        match proof.kind {
            ProofKind::Fail => firings.fails += 1,
            ProofKind::Success => {
                firings.tests += 1;
                // The reference counts a proof once its sentence has
                // translated, before it compares what was written.
                if let Ok((idx, _)) = read_as_a_proof(&mut parser, &proof.sentence) {
                    if idx > 0 {
                        firings.bump(idx);
                    }
                }
            }
        }
    }
    Ok(())
}

/// A chain of phrasebooks, each a name and its text, loaded in order into a
/// fresh grammar, each book's proofs counted as it loads.
pub fn load_chain_counting(
    prelude: &str,
    chain: &[(&str, &str)],
) -> Result<(Grammar, Firings), Refusal> {
    let mut g = Grammar::new(prelude);
    let mut firings = Firings::default();
    for (source_name, text) in chain {
        load_counting(&mut g, text, source_name, &mut firings)?;
    }
    Ok((g, firings))
}

/// The rules of the phrasebooks, by their 1-based indices, that no proof
/// fires: the report's first list. A built-in rule is the engine's and is
/// never one of them.
pub fn unproven(g: &Grammar, firings: &Firings) -> Vec<usize> {
    (g.prelude_count() + 1..=g.rule_count())
        .filter(|idx| firings.of_rule(*idx) == 0)
        .collect()
}

/// VBA `EnglishRuleCoverageReport`'s text: the rules no proof fires and the
/// rules one proof fires, each by its pattern and its source, the proofs
/// that belong to no rule, and the tally. A rule two or more proofs fire is
/// counted and never listed.
pub fn report(g: &Grammar, firings: &Firings, title: &str) -> String {
    let rule_count = g.rule_count() - g.prelude_count();
    let mut zero = String::new();
    let mut one = String::new();
    let (mut zero_count, mut one_count, mut two_plus_count) = (0usize, 0usize, 0usize);
    for idx in g.prelude_count() + 1..=g.rule_count() {
        let line = format!("  {} [{}]\r\n", g.rules()[idx - 1].text, g.rule_source(idx));
        match firings.of_rule(idx) {
            0 => {
                zero.push_str(&line);
                zero_count += 1;
            }
            1 => {
                one.push_str(&line);
                one_count += 1;
            }
            _ => two_plus_count += 1,
        }
    }
    let mut r = format!("=== PHRASEBOOK TEST COVERAGE: {title} ===\r\n");
    r.push_str(&format!("Rules: {rule_count}\r\n\r\n"));
    r.push_str(&format!(
        "--- Zero tests, {zero_count} rule(s) ---\r\n{zero}\r\n"
    ));
    r.push_str(&format!(
        "--- Exactly one test, {one_count} rule(s) ---\r\n{one}\r\n"
    ));
    r.push_str(&format!(
        "test-fail proofs (file-level, never attributed to a rule): {}\r\n",
        firings.fails()
    ));
    r.push_str(&format!(
        "test-success proofs for a structural form, not a phrase rule: {}\r\n\r\n",
        firings.tests() - firings.fired()
    ));
    r.push_str(&format!(
        "=== SUMMARY: {two_plus_count}/{rule_count} rules have 2+ tests; {one_count} have exactly one; {zero_count} have zero ==="
    ));
    r
}

/// VBA `Dir$(vocabPath)`: a path's file name, which heads the report.
fn file_name_of(path: &str) -> &str {
    path.rsplit(['\\', '/']).next().unwrap_or(path)
}

/// VBA `EnglishRuleCoverageReport`: one phrasebook loaded into a fresh
/// grammar under the name given, which is its rules' source, and reported
/// under its file name. A failing proof refuses the load, and there is no
/// report of a phrasebook that does not load.
pub fn english_rule_coverage_report(
    prelude: &str,
    text: &str,
    source_name: &str,
) -> Result<String, Refusal> {
    let (g, firings) = load_chain_counting(prelude, &[(source_name, text)])?;
    Ok(report(&g, &firings, file_name_of(source_name)))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::sha256::sha256_hex_skipping_whitespace;

    const PRELUDE: &str = include_str!("../../../scripts/prelude.vla");
    const ENGLISH: &str = include_str!("../../../scripts/polyglotta/english.vla");
    const ESPANOL: &str = include_str!("../../../scripts/polyglotta/espanol.vla");
    /// The reference's two exports of english.vla, each written in Excel.
    const EXPANDED: &str = include_str!("../../../scripts/polyglotta/english_expanded.vla");
    const EXPORT: &str = include_str!("../../../scripts/polyglotta/english_coverage.txt");

    /// Every rule of a chain's phrasebooks fired by a proof, or the rules
    /// that are not, by name.
    fn every_rule_is_proven(chain: &[(&str, &str)]) {
        let names: Vec<&str> = chain.iter().map(|(name, _)| *name).collect();
        let (g, firings) = load_chain_counting(PRELUDE, chain)
            .unwrap_or_else(|e| panic!("{} does not load: {}", names.join(" then "), e.text));
        let bare: Vec<String> = unproven(&g, &firings)
            .into_iter()
            .map(|idx| format!("  {} [{}]", g.rules()[idx - 1].text, g.rule_source(idx)))
            .collect();
        assert!(
            bare.is_empty(),
            "{} rule(s) of {} are fired by no proof: each wants a test-success whose sentence it reads, and a proof under a rule that an earlier rule reads is no proof of it:\n{}",
            bare.len(),
            names.join(" then "),
            bare.join("\n")
        );
    }

    #[test]
    fn every_rule_of_english_vla_is_fired_by_a_proof() {
        every_rule_is_proven(&[("english.vla", ENGLISH)]);
    }

    #[test]
    fn every_rule_of_the_spanish_edition_s_chain_is_fired_by_a_proof() {
        // distros/espanol/distro.vla: english.vla, then the overlay.
        every_rule_is_proven(&[("english.vla", ENGLISH), ("espanol.vla", ESPANOL)]);
    }

    #[test]
    fn every_rule_of_each_dialect_is_fired_by_a_proof() {
        // distros/english/distro.vla's other dialects, each over the base as
        // the edition loads it.
        const DIALECTS: [(&str, &str); 6] = [
            (
                "dansk.vla",
                include_str!("../../../scripts/polyglotta/dansk.vla"),
            ),
            (
                "deutsche.vla",
                include_str!("../../../scripts/polyglotta/deutsche.vla"),
            ),
            (
                "esperanto.vla",
                include_str!("../../../scripts/polyglotta/esperanto.vla"),
            ),
            (
                "francais.vla",
                include_str!("../../../scripts/polyglotta/francais.vla"),
            ),
            (
                "latin.vla",
                include_str!("../../../scripts/polyglotta/latin.vla"),
            ),
            (
                "pirate.vla",
                include_str!("../../../scripts/polyglotta/pirate.vla"),
            ),
        ];
        for dialect in DIALECTS {
            every_rule_is_proven(&[("english.vla", ENGLISH), dialect]);
        }
    }

    /// A line of the export with its rule's source cut to a file's name:
    /// the reference names a source by the path Excel loaded it from, which
    /// is one machine's.
    fn portable(line: &str) -> String {
        if let (Some(open), true) = (line.rfind(" ["), line.ends_with(']')) {
            let path = &line[open + 2..line.len() - 1];
            return format!("{} [{}]", &line[..open], file_name_of(path));
        }
        line.to_string()
    }

    /// Whether an expanded phrasebook the reference exported is of this
    /// source: its second line is stamped with the hash of the source's
    /// bytes that are not white space (`EnglishSourceHash`).
    fn exported_from(expanded: &str, source: &str) -> bool {
        let (hex, count) = sha256_hex_skipping_whitespace(source.as_bytes());
        let stamp = format!("source-hash: sha256:{hex} over {count} non-whitespace bytes");
        expanded.lines().nth(1).is_some_and(|l| l.contains(&stamp))
    }

    #[test]
    fn an_export_is_told_from_one_of_another_phrasebook() {
        // The one test below that stands down does so by this, so it is
        // held both ways: SHA-256's own vector for `abc`, the white space
        // between its letters no part of it.
        let expanded = "; GENERATED\n; source-hash: sha256:BA7816BF8F01CFEA414140DE5DAE2223B00361A396177A9CB410FF61F20015AD over 3 non-whitespace bytes - the rest of the line\n";
        assert!(exported_from(expanded, "a b\r\n\tc"));
        assert!(!exported_from(expanded, "a b d"));
        assert!(!exported_from("; GENERATED\n", "abc"));
    }

    #[test]
    fn the_report_of_english_vla_is_the_reference_s_export() {
        // Which rules no proof fires, which one does and which more do, and
        // the proofs that fire none, as Excel found them and as this
        // matcher finds them. The coverage export carries no stamp of its
        // own; the expanded phrasebook, exported at the same sitting, does.
        // While the phrasebook is ahead of its exports there is nothing to
        // hold, and the checks that read the expanded export say STALE
        // until both are made again.
        if !exported_from(EXPANDED, ENGLISH) {
            eprintln!("english.vla is ahead of its exports: the coverage report is held to nothing until both are exported again");
            return;
        }
        let ours = english_rule_coverage_report(PRELUDE, ENGLISH, "english.vla").unwrap();
        let ours: Vec<&str> = ours.split("\r\n").collect();
        let theirs: Vec<String> = EXPORT.lines().map(portable).collect();
        for (at, line) in theirs.iter().enumerate() {
            assert_eq!(
                ours.get(at).copied().unwrap_or("(no such line)"),
                line,
                "line {} of scripts/polyglotta/english_coverage.txt, the reference's export, is not this matcher's: either the two fire a different rule for a proof, or the report was exported before the phrasebook's last change and wants exporting again (Phrasebook Test Coverage)",
                at + 1
            );
        }
        assert_eq!(ours.len(), theirs.len(), "the two reports' lengths");
    }

    /// TestRuleCoverage's fixture: three rules that no, one and two proofs
    /// fire, and a refusal's proof.
    const THREE_RULES: &str = "(english-vla \"warm cell {r:cell}\" (debug-print {r}))\n\n\
        (english-vla \"glow cell {r:cell}\" (debug-print {r}))\n\
        (test-success \"Glow cell B2.\" (debug-print \"b2\"))\n\n\
        (english-vla \"cool cell {r:cell}\" (debug-print {r}))\n\
        (test-success \"Cool cell B2.\" (debug-print \"b2\"))\n\
        (test-success \"Cool cell C3.\" (debug-print \"c3\"))\n\n\
        (test-fail \"Bad thing.\" \"Don't understand\")";

    #[test]
    fn the_report_is_testrulecoverage_s_whole() {
        // The reference's test pins eight things of this report; here they
        // are the report, every line of it.
        let report = english_rule_coverage_report(
            PRELUDE,
            THREE_RULES,
            "C:\\Temp\\vla_rulecoverage_vocab.vla",
        )
        .unwrap();
        let want = [
            "=== PHRASEBOOK TEST COVERAGE: vla_rulecoverage_vocab.vla ===",
            "Rules: 3",
            "",
            "--- Zero tests, 1 rule(s) ---",
            "  warm cell {r:cell} [C:\\Temp\\vla_rulecoverage_vocab.vla]",
            "",
            "--- Exactly one test, 1 rule(s) ---",
            "  glow cell {r:cell} [C:\\Temp\\vla_rulecoverage_vocab.vla]",
            "",
            "test-fail proofs (file-level, never attributed to a rule): 1",
            "test-success proofs for a structural form, not a phrase rule: 0",
            "",
            "=== SUMMARY: 1/3 rules have 2+ tests; 1 have exactly one; 1 have zero ===",
        ];
        assert_eq!(report, want.join("\r\n"));
        assert!(
            !report.contains("cool cell"),
            "a rule two proofs fire is counted, never listed"
        );
    }

    #[test]
    fn a_proof_under_a_rule_another_rule_reads_is_no_proof_of_it() {
        // The audit's own case, seen from the proofs. The rule that reads a
        // cell stands after its twin that reads a range, which takes every
        // cell said without its word: its proof passes, the range's rule
        // writing the same, and the rule is fired by nothing. A count by
        // position gives it one proof.
        let text = "(english-vla \"zap [range] {r:range}\" (debug-print (range {r})))\n\
                    (test-success \"Zap range A1:B2.\" (debug-print (range \"a1:b2\")))\n\
                    (english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))\n\
                    (test-success \"Zap A1.\" (debug-print (range \"a1\")))";
        let (g, firings) = load_chain_counting(PRELUDE, &[("phrasebook", text)]).unwrap();
        let first = g.prelude_count() + 1;
        assert_eq!(firings.of_rule(first), 2);
        assert_eq!(firings.of_rule(first + 1), 0);
        assert_eq!(unproven(&g, &firings), vec![first + 1]);
        assert_eq!(g.rules()[first].text, "zap [cell] {r:cell}");
    }

    #[test]
    fn a_proof_the_engine_s_own_forms_read_is_counted_for_the_rule_inside_it() {
        // An If with a rule's sentence after its comma fires that rule; a
        // built-in rule's firing is counted and is no phrasebook rule's; and
        // a form with no rule in it is the report's structural proof.
        let text = "(english-vla \"glow cell {r:cell}\" (debug-print {r}))\n\
                    (test-success \"If 1 is 1, glow cell B2.\" (if (= (vlacompare 1 1) 0) (then (debug-print \"b2\"))))\n\
                    (test-success \"If 1 is 1, show 5.\" (if (= (vlacompare 1 1) 0) (then (msgbox 5))))\n\
                    (test-success \"Create a number called total.\" (dim total Double))";
        let (g, firings) = load_chain_counting(PRELUDE, &[("phrasebook", text)]).unwrap();
        let glow = g.prelude_count() + 1;
        assert_eq!(firings.of_rule(glow), 1);
        assert_eq!(firings.tests(), 3);
        assert_eq!(
            firings.fired(),
            2,
            "the If over show fires the built-in show"
        );
        let report = report(&g, &firings, "phrasebook");
        assert!(
            report.contains("test-success proofs for a structural form, not a phrase rule: 1\r\n"),
            "{report}"
        );
    }

    #[test]
    fn a_rule_written_again_by_a_later_book_is_counted_from_that_book_s_proofs() {
        // The base proves its rule twice. The overlay writes the rule again
        // in its place and proves it once: one proof fires the rule that
        // stands, and the two that fired the rule it replaced are not its
        // own. A book that overrides and proves nothing leaves it unproven.
        let base = "(english-vla \"glow cell {r:cell}\" (debug-print {r}))\n\
                    (test-success \"Glow cell B2.\" (debug-print \"b2\"))\n\
                    (test-success \"Glow cell C3.\" (debug-print \"c3\"))";
        let over = "(english-vla-override \"glow cell {r:cell}\" (msgbox {r}))\n\
                    (test-success \"Glow cell B2.\" (msgbox \"b2\"))";
        let bare = "(english-vla-override \"glow cell {r:cell}\" (msgbox {r}))";
        let (g, firings) =
            load_chain_counting(PRELUDE, &[("base.vla", base), ("over.vla", over)]).unwrap();
        let glow = g.prelude_count() + 1;
        assert_eq!(g.rule_source(glow), "over.vla (overrides base.vla)");
        assert_eq!(firings.of_rule(glow), 1);
        assert_eq!(firings.tests(), 3);
        let (g, firings) =
            load_chain_counting(PRELUDE, &[("base.vla", base), ("bare.vla", bare)]).unwrap();
        assert_eq!(unproven(&g, &firings), vec![glow]);
    }

    #[test]
    fn a_later_book_s_proof_counts_for_the_earlier_book_s_rule_it_fires() {
        // A book over another may prove a sentence the base's rule reads:
        // the proof is that rule's, whichever file holds it.
        let base = "(english-vla \"glow cell {r:cell}\" (debug-print {r}))";
        let over = "(test-success \"Glow cell B2.\" (debug-print \"b2\"))";
        let (g, firings) = load_chain_counting(PRELUDE, &[("base.vla", base)]).unwrap();
        let glow = g.prelude_count() + 1;
        assert_eq!(unproven(&g, &firings), vec![glow]);
        let (g, firings) =
            load_chain_counting(PRELUDE, &[("base.vla", base), ("over.vla", over)]).unwrap();
        assert_eq!(firings.of_rule(glow), 1);
        assert!(unproven(&g, &firings).is_empty());
    }

    #[test]
    fn a_phrasebook_whose_proof_fails_has_no_report() {
        let text = "(english-vla \"glow cell {r:cell}\" (debug-print {r}))\n\
                    (test-success \"Glow cell B2.\" (debug-print \"c3\"))";
        let refusal = english_rule_coverage_report(PRELUDE, text, "phrasebook.vla").unwrap_err();
        assert_eq!(refusal.id, "english-test-failed");
    }
}
