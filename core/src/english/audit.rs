//! The phrasebook audit: VLA_SentenceEngine.bas's `EnglishAuditPhrasebook`
//! and `EnglishAuditText`, and under them `AuditCrossRuleShadow` (F.4's
//! shape 1), written again over the port's matcher. The add-in asks it in
//! `? VlaSelfTests()` and at `VlaBuildAddin`'s first gate, which refuses a
//! build on any line; the door asks it as `frazaro audit-phrasebook`, and
//! the tests below ask it of the phrasebooks the repository ships.
//!
//! A report is the warnings a load registered (F.4's shape 2: a word of a
//! rule that the expression before it would take, a word dropped before a
//! slot, and under `EnglishAuditText` a rule that duplicates another, which
//! a load refuses), then the audit's own lines, in the reference's words,
//! which stand in code here as they do there and as the registration
//! warnings do in `grammar.rs`.
//!
//! The audit asks of each rule whether it can fire at all. Every shape a
//! rule can present (`Rule::sigs`) whose first word an earlier rule may
//! begin with is made a sentence, each slot a token of its category, and
//! the matcher is asked whose sentence it is (`last_rule_idx`, the
//! reference's `mLastRuleIdx`). The first sentence says each reference as a
//! name in quotes, which every reference slot takes alike, so it goes to
//! the earliest rule with those words. Where another rule takes it, the
//! second sentence says each reference as a bare token of its own shape
//! (`a1`, `a1:b2`, `x`, `xxxx`, `red`), which a slot of another category
//! may refuse, and the shape is a line of the report only when that
//! sentence does not reach its rule either (G-PARAPHRASE). So a rule that
//! reads a range is alive after its twin that reads a cell, `put 5 into
//! a1:b2.` being its own, and the same two the other way round are a line,
//! a range's slot taking every cell.
//!
//! This is the reference's twin, function for function, and a change to
//! either audit is a change to both: the cases below are
//! `TestF4CrossRuleShadow`'s pins (src/VLA_Tests_Grammar.bas), each held to
//! the whole report the reference's words make of it. One thing is this
//! file's own. A sentence the audit makes that the tokenizer refuses (a
//! rule one of whose words holds a character no sentence may) is asked of
//! no rule and passed over; the reference passes on under `On Error Resume
//! Next` and asks the sentence before it again. Neither says of such a rule
//! that it can read nothing.
//!
//! Its includes and its rules' texts stand in the test region below, which
//! `check_kernel_boundary.ps1` and `check_crate_package.ps1` read as a
//! file's own `mod tests`.

use std::collections::HashSet;

use crate::intrinsics::fold;
use crate::messages::Refusal;

use super::grammar::Grammar;
use super::matcher::Parser;
use super::tokenize::tokenize;

/// VBA `CategoryPlaceholderValue`: one token a slot of the category takes,
/// chosen against the validators. A name in quotes passes every reference
/// slot (`match_ref_token`), so one placeholder covers text, range, cell,
/// column, sheet, color and their lists.
fn category_placeholder_value(cat: &str) -> &'static str {
    match cat {
        "name" | "var" => "x",
        "expr" => "5",
        "cond" => "5 is empty",
        "role" | "relation" => "x",
        "conditions" => "the x is y",
        "clause" => "\"x\" is y",
        "question" => "whether \"x\" is y",
        _ => "\"x\"",
    }
}

/// VBA `CategoryBareValue` (G-PARAPHRASE): the token of a reference
/// category's own shape that needs no quotes, what `ref_shape_ok` asks of a
/// bare word, or nothing where the category has none. A sheet's is a word no
/// other category takes: four letters, so no column, and no digit, so no cell.
fn category_bare_value(cat: &str) -> &'static str {
    match cat {
        "cell" => "a1",
        "range" => "a1:b2",
        "column" => "x",
        "sheet" => "xxxx",
        "color" => "red",
        _ => "",
    }
}

/// VBA `Split(sig, "|")`: a signature's pieces, none for the empty text.
fn pieces_of(sig: &str) -> Vec<&str> {
    if sig.is_empty() {
        Vec::new()
    } else {
        sig.split('|').collect()
    }
}

/// A piece that is a slot, `{category}`, as its category.
fn slot_category(piece: &str) -> Option<&str> {
    if piece.starts_with('{') && piece.ends_with('}') {
        Some(&piece[1..piece.len() - 1])
    } else {
        None
    }
}

/// VBA `SignatureToSentence`: one sentence of one shape. A literal piece
/// travels as it is, a slot becomes its category's token, an omitted
/// optional adds nothing, and the period is `try_phrase`'s own requirement.
/// With `bare`, a slot whose category has a bare token of its own shape
/// takes that token: the second sentence the audit asks.
pub(super) fn signature_to_sentence(sig: &str, bare: bool) -> String {
    let mut words: Vec<&str> = Vec::new();
    for piece in pieces_of(sig) {
        if piece.is_empty() {
            continue;
        }
        match slot_category(piece) {
            Some(cat) => {
                let mut filler = if bare { category_bare_value(cat) } else { "" };
                if filler.is_empty() {
                    filler = category_placeholder_value(cat);
                }
                words.push(filler);
            }
            None => words.push(piece),
        }
    }
    format!("{}.", words.join(" "))
}

/// VBA `SignatureLeadKey`: the word a shape's sentence begins with, and
/// whether a slot begins it, which is a rule the dispatcher tries for every
/// sentence (`DispatchIndex`'s universal list). A shape of nothing but
/// omitted optionals could match anything, and is universal too.
fn signature_lead_key(sig: &str) -> (String, bool) {
    for piece in pieces_of(sig) {
        if piece.is_empty() {
            continue;
        }
        return match slot_category(piece) {
            Some(cat) => (category_placeholder_value(cat).to_string(), true),
            None => (piece.to_string(), false),
        };
    }
    (String::new(), true)
}

/// The rule a sentence goes to, by its 1-based index, or 0 for none: the
/// sentence through `ParseStmt` as the audit sends it, a refusal passed
/// over, and `mLastRuleIdx` read after it. A sentence the tokenizer refuses
/// goes to no rule (this file's own, as its head says).
fn rule_fired(parser: &mut Parser, sentence: &str) -> usize {
    let Ok(toks) = tokenize(sentence) else {
        return 0;
    };
    // LX5.1: `set_tokens` is `CanonicalizeStructuralWords`, and it clears
    // the last rule's index.
    parser.set_tokens(toks);
    let mut pos = 1;
    let _ = parser.parse_stmt(&mut pos, 0);
    parser.last_rule_idx
}

/// VBA `AuditCrossRuleShadow`: the lines it adds to the warnings, one for
/// each shape of a phrasebook's rule that an earlier rule claims and its own
/// rule never reaches.
///
/// One parser serves the whole walk, as the reference's module state does:
/// the names its probes assign and declare are kept from one sentence to
/// the next and are no translation's, and a probe records no call, no rule
/// cell and no question, since none is a program's (`in_program`).
fn audit_cross_rule_shadow(g: &Grammar) -> Vec<String> {
    let rules = g.rules();
    let mut parser = Parser::new(g);
    let mut lines: Vec<String> = Vec::new();
    // `seenKeys` and `anyUniversalSeen`: what an earlier rule may begin
    // with. A probe is made only where one could claim the shape, which is
    // the dispatcher's own first-key rule and no sampling. A Collection's
    // keys compare by their fold (`has_keyed`).
    let mut seen_keys: HashSet<String> = HashSet::new();
    let mut any_universal_seen = false;
    for (at, rule) in rules.iter().enumerate() {
        let idx = at + 1;
        if idx > g.prelude_count() {
            // One rule's branches may make the same sentence twice.
            let mut seen: HashSet<String> = HashSet::new();
            for sig in &rule.sigs {
                let (lead_key, _) = signature_lead_key(sig);
                if !any_universal_seen && !seen_keys.contains(&fold(&lead_key)) {
                    continue;
                }
                let sentence = signature_to_sentence(sig, false);
                if !seen.insert(fold(&sentence)) {
                    continue;
                }
                let claimed_by = rule_fired(&mut parser, &sentence);
                if claimed_by == 0 || claimed_by == idx {
                    continue;
                }
                // G-PARAPHRASE: asked once more, each reference a bare
                // token of its own shape, and reported only when that
                // sentence does not reach this rule either.
                let bare_sentence = signature_to_sentence(sig, true);
                let reached =
                    bare_sentence != sentence && rule_fired(&mut parser, &bare_sentence) == idx;
                if !reached {
                    lines.push(format!(
                        "pattern '{}': its own shape '{sig}' (synthesized sentence: \"{sentence}\") is claimed by an earlier rule, '{}' [from {}] - this rule can never fire for that shape",
                        rule.text,
                        rules[claimed_by - 1].text,
                        g.rule_source(claimed_by)
                    ));
                }
            }
        }
        // VBA `RecordDispatchKeys`: this rule's own first words, for the
        // rules after it.
        for sig in &rule.sigs {
            let (key, is_universal) = signature_lead_key(sig);
            if is_universal {
                any_universal_seen = true;
            } else {
                seen_keys.insert(fold(&key));
            }
        }
    }
    lines
}

/// What the audit says of a grammar as it stands loaded: the warnings its
/// loads registered, then one line for each shape of a phrasebook's rule
/// that an earlier rule claims and its own rule never reaches. Nothing when
/// the phrasebooks are clean. The grammar is left as it was, where the
/// reference adds its lines to the warnings it keeps.
pub fn lines(g: &Grammar) -> Vec<String> {
    let mut all = g.lint_warnings().to_vec();
    all.extend(audit_cross_rule_shadow(g));
    all
}

/// VBA `AuditWarnings`: the lines as the add-in's build prints them, each
/// after `AUDIT: ` and ended as the reference ends it, or the empty text.
pub fn report(lines: &[String]) -> String {
    lines.iter().map(|w| format!("AUDIT: {w}\r\n")).collect()
}

/// VBA `EnglishAuditPhrasebook`: a chain of phrasebooks, each a name and
/// its text, loaded in order into a fresh grammar and audited whole. A load
/// runs every proof, so a failing proof refuses here before the audit
/// reports, and so does a rule that duplicates another unmarked.
pub fn english_audit_phrasebook(prelude: &str, chain: &[(&str, &str)]) -> Result<String, Refusal> {
    let mut g = Grammar::new(prelude);
    for (source_name, text) in chain {
        g.load_vocabulary_text(text, source_name)?;
    }
    Ok(report(&lines(&g)))
}

/// VBA `EnglishAuditText`: the same audit of one text. In audit mode a
/// duplicate a load would refuse is a recorded warning, and the walk goes on.
pub fn english_audit_text(prelude: &str, text: &str, source_name: &str) -> Result<String, Refusal> {
    let mut g = Grammar::new(prelude);
    g.audit_mode = true;
    let loaded = g.load_vocabulary_text(text, source_name);
    g.audit_mode = false;
    loaded?;
    Ok(report(&lines(&g)))
}

#[cfg(test)]
mod tests {
    use super::*;

    const PRELUDE: &str = include_str!("../../../scripts/prelude.vla");
    const ENGLISH: &str = include_str!("../../../scripts/polyglotta/english.vla");
    const ESPANOL: &str = include_str!("../../../scripts/polyglotta/espanol.vla");

    /// A chain audited as `VlaBuildAddin`'s first gate audits it, and the
    /// build refused on any line.
    fn audited_clean(chain: &[(&str, &str)]) {
        let names: Vec<&str> = chain.iter().map(|(name, _)| *name).collect();
        let report = english_audit_phrasebook(PRELUDE, chain)
            .unwrap_or_else(|e| panic!("{} does not load: {}", names.join(" then "), e.text));
        assert!(
            report.is_empty(),
            "the phrasebook audit of {} has {} line(s), and the add-in's build refuses on any:\n{}",
            names.join(" then "),
            report.lines().count(),
            report
        );
    }

    #[test]
    fn english_vla_audits_clean() {
        // TestF4RealCorpusShadow: no rule of the phrasebook stands where an
        // earlier rule takes its every sentence.
        audited_clean(&[("english.vla", ENGLISH)]);
    }

    #[test]
    fn the_spanish_edition_s_chain_audits_clean() {
        // distros/espanol/distro.vla: english.vla, then the overlay.
        audited_clean(&[("english.vla", ENGLISH), ("espanol.vla", ESPANOL)]);
    }

    #[test]
    fn a_report_is_the_load_s_warnings_and_then_the_audit_s_lines() {
        // A word an expression would take, which the load registers, and a
        // rule its twin above takes whole, which the audit finds: the first
        // stands first, and a grammar asked twice answers the same, nothing
        // of the audit kept in it.
        let text = "(english-vla \"zap [range] {r:range}\" (debug-print (range {r})))\n\
                    (english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))\n\
                    (english-vla \"tally {e:expr} plus {f:expr}\" (debug-print (+ {e} {f})))";
        let mut g = Grammar::new(PRELUDE);
        g.audit_mode = true;
        g.load_vocabulary_text(text, "phrasebook").unwrap();
        g.audit_mode = false;
        let found = lines(&g);
        assert_eq!(found.len(), 2, "{found:?}");
        assert!(
            found[0].starts_with("pattern 'tally {e:expr} plus {f:expr}': literal 'plus'"),
            "{}",
            found[0]
        );
        assert!(
            found[1].starts_with("pattern 'zap [cell] {r:cell}': its own shape 'zap|{cell}'"),
            "{}",
            found[1]
        );
        assert_eq!(lines(&g), found);
        assert_eq!(g.lint_warnings().len(), 1);
        assert_eq!(
            report(&found),
            format!("AUDIT: {}\r\nAUDIT: {}\r\n", found[0], found[1])
        );
        assert_eq!(report(&[]), "");
    }

    #[test]
    fn a_chain_loads_as_the_add_in_loads_it_before_it_is_audited() {
        // A failing proof refuses, and so does a rule that duplicates another
        // unmarked: the audit never reports over a phrasebook a load refuses.
        let unproven = "(english-vla \"zap {n:expr}\" (debug-print {n}))\n\
                        (test-success \"Zap 5.\" \"(debug-print 6)\")";
        let refusal = english_audit_phrasebook(PRELUDE, &[("unproven.vla", unproven)]).unwrap_err();
        assert!(refusal.text.contains("Zap 5."), "{}", refusal.text);
        let twice = "(english-vla \"zap {n:expr}\" (debug-print {n}))\n\
                     (english-vla \"zap {n:expr}\" (debug-print {n}))";
        let refusal = english_audit_phrasebook(PRELUDE, &[("twice.vla", twice)]).unwrap_err();
        assert_eq!(refusal.id, "english-rule-shadow");
        // The same text under `EnglishAuditText` is a report, the duplicate a
        // line of it.
        let report = english_audit_text(PRELUDE, twice, "phrasebook").unwrap();
        assert!(report.contains("duplicates"), "{report}");
        // A book over the one before it: the line names the file each rule
        // came from.
        let base = "(english-vla \"zap [range] {r:range}\" (debug-print (range {r})))";
        let over = "(english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))";
        assert_eq!(
            english_audit_phrasebook(PRELUDE, &[("base.vla", base), ("over.vla", over)]).unwrap(),
            "AUDIT: pattern 'zap [cell] {r:cell}': its own shape 'zap|{cell}' (synthesized sentence: \"zap \"x\".\") is claimed by an earlier rule, 'zap [range] {r:range}' [from base.vla] - this rule can never fire for that shape\r\n"
        );
    }

    #[test]
    fn a_sentence_the_tokenizer_refuses_is_passed_over() {
        // A rule one of whose words holds a character no sentence may: the
        // sentence made of its shape is refused before any rule is asked,
        // and the audit, which a person's phrasebook reaches at the door,
        // goes on to the next shape.
        let text = "(english-vla \"zap the widget {n:expr}\" (debug-print {n}))\n\
                    (english-vla \"zap $ {n:expr}\" (debug-print {n}))\n\
                    (english-vla \"zap [range] {r:range}\" (debug-print (range {r})))\n\
                    (english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))";
        assert!(tokenize("zap $ 5.").is_err());
        let report = english_audit_text(PRELUDE, text, "phrasebook").unwrap();
        assert_eq!(report.lines().count(), 1, "{report}");
        assert!(
            report.starts_with("AUDIT: pattern 'zap [cell] {r:cell}'"),
            "{report}"
        );
    }

    #[test]
    fn the_audit_s_cases_are_testf4crossruleshadow_s_pins() {
        // Each text is the pin's, in its order there, and each report is
        // whole: where the reference's pin looks for the words "claimed by
        // an earlier rule, '<that rule>'", this holds the line they stand in.
        let cases: [(&str, &str, &str); 6] = [
            (
                "a rule shadowed by an earlier :expr slot is flagged",
                "(english-vla \"show cell in column {c:column} row {n:expr}\" (debug-print (cells {n} {c})))",
                "AUDIT: pattern 'show cell in column {c:column} row {n:expr}': its own shape 'show|cell|in|column|{column}|row|{expr}' (synthesized sentence: \"show cell in column \"x\" row 5.\") is claimed by an earlier rule, 'show {e:expr}' [from (built-in)] - this rule can never fire for that shape\r\n",
            ),
            (
                "the audit stays clean when no earlier rule can claim the shape",
                "(english-vla \"zap the widget {n:expr}\" (debug-print {n}))",
                "",
            ),
            (
                "a rule that reads a range is alive after its twin that reads a cell",
                "(english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))\n(english-vla \"zap [range] {r:range}\" (debug-print (range {r})))",
                "",
            ),
            (
                "a rule that reads a cell is reported after its twin that reads a range",
                "(english-vla \"zap [range] {r:range}\" (debug-print (range {r})))\n(english-vla \"zap [cell] {r:cell}\" (debug-print (range {r})))",
                "AUDIT: pattern 'zap [cell] {r:cell}': its own shape 'zap|{cell}' (synthesized sentence: \"zap \"x\".\") is claimed by an earlier rule, 'zap [range] {r:range}' [from phrasebook] - this rule can never fire for that shape\r\n",
            ),
            (
                "a rule that names a sheet is alive after one that reads a range there",
                "(english-vla \"zap {a:range} onto {b:range}\" (debug-print (range {b})))\n(english-vla \"zap {a:range} onto {s:sheet}\" (debug-print {s}))",
                "",
            ),
            (
                "a rule that reads a range is reported after one that names a sheet there",
                "(english-vla \"zap {a:range} onto {s:sheet}\" (debug-print {s}))\n(english-vla \"zap {a:range} onto {b:range}\" (debug-print (range {b})))",
                "AUDIT: pattern 'zap {a:range} onto {b:range}': its own shape 'zap|{range}|onto|{range}' (synthesized sentence: \"zap \"x\" onto \"x\".\") is claimed by an earlier rule, 'zap {a:range} onto {s:sheet}' [from phrasebook] - this rule can never fire for that shape\r\n",
            ),
        ];
        for (name, text, want) in cases {
            let report = english_audit_text(PRELUDE, text, "phrasebook")
                .unwrap_or_else(|e| panic!("{name}: {}", e.text));
            assert_eq!(report, want, "{name}");
        }
    }

    #[test]
    fn a_shape_is_asked_in_quotes_and_then_in_bare_tokens() {
        // The five categories `ref_shape_ok` judges, each with the bare
        // token the second sentence says for it.
        for (sig, quoted, bare) in [
            ("zap|{cell}", "zap \"x\".", "zap a1."),
            ("zap|{range}", "zap \"x\".", "zap a1:b2."),
            ("zap|{column}", "zap \"x\".", "zap x."),
            ("zap|{sheet}", "zap \"x\".", "zap xxxx."),
            ("zap|{color}", "zap \"x\".", "zap red."),
        ] {
            assert_eq!(signature_to_sentence(sig, false), quoted, "{sig}");
            assert_eq!(signature_to_sentence(sig, true), bare, "{sig}");
        }
        // A slot that is no reference says the same token both times, so a
        // shape of such slots alone has no second sentence to ask.
        for (sig, sentence) in [
            ("set|{var}|to|{expr}", "set x to 5."),
            ("note|{text}|for|{name}", "note \"x\" for x."),
            ("stop|when|{cond}", "stop when 5 is empty."),
            ("write|that|{clause}", "write that \"x\" is y."),
            (
                "ask|{question}|of|{relation}",
                "ask whether \"x\" is y of x.",
            ),
            ("where|{conditions}|as|{role}", "where the x is y as x."),
            ("list|{range-list}", "list \"x\"."),
        ] {
            assert_eq!(signature_to_sentence(sig, false), sentence, "{sig}");
            assert_eq!(signature_to_sentence(sig, true), sentence, "{sig}");
        }
        // The two sentences of a whole shape, as the audit asks them of the
        // phrasebook's pairs.
        assert_eq!(
            signature_to_sentence("put|{expr}|into|{range}", false),
            "put 5 into \"x\"."
        );
        assert_eq!(
            signature_to_sentence("put|{expr}|into|{range}", true),
            "put 5 into a1:b2."
        );
        assert_eq!(
            signature_to_sentence("copy|{range}|to|{sheet}", true),
            "copy a1:b2 to xxxx."
        );
        // A pattern of nothing is its period.
        assert_eq!(signature_to_sentence("", false), ".");
    }

    #[test]
    fn a_shape_s_lead_key_is_its_first_word_or_its_slot_s_token() {
        assert_eq!(
            signature_lead_key("put|{expr}|into|{cell}"),
            ("put".to_string(), false)
        );
        // A slot first: its placeholder is the sentence's first word, and
        // the rule is one the dispatcher tries for every sentence.
        assert_eq!(
            signature_lead_key("{expr}|goes|into|{cell}"),
            ("5".to_string(), true)
        );
        assert_eq!(
            signature_lead_key("{var}|is|{expr}"),
            ("x".to_string(), true)
        );
        assert_eq!(
            signature_lead_key("{sheet}|is|hidden"),
            ("\"x\"".to_string(), true)
        );
        assert_eq!(signature_lead_key(""), (String::new(), true));
    }
}
