//! The expand golden (VLA.3): the expander held to the reference's
//! expansion of one fixture, case for case.
//!
//! `testdata/expand.txt`, a copy of `scripts/expand.txt` held byte for byte
//! by `check_crate_data`, holds cases under `=== name`, each one VLA text.
//! `testdata/expand_golden.txt` is what `VlaWriteExpandGolden`
//! (`VLA_Tests.bas`) writes of them: each case's header, then
//! `EXPANDED<TAB><applications fired>` and the text `VlaExpandText` prints,
//! or `REFUSED<TAB><id><TAB><text>`. This writes the same records from the
//! port and holds them to that file whole, so that the thirty-one
//! expand-time primitives, the walk's forms and the macro system around
//! them answer one text the same way in both implementations (SD-18: the
//! reference's file is the one that decides). And it holds the loop's
//! claim in miniature (VLA.5): the kit's `cells` walker and its `each`
//! twin, two cases of the fixture, write the same rows; the define's
//! (VLA.6): a block's labels and names written from one list and the stop
//! rule by names write the rows their twin by addresses writes, Kairos's
//! own stop among them; and VLA.15's: a block's labels and words from
//! entries `list?` tells apart, a word or a pair, a fill citing a word
//! anchored, and `count` at a word through `first-cell-expand`, each fill
//! the row its twin by addresses writes; and VLA.9's: a `put` by its named
//! pieces, in two orders, writing the rows of a `put` by position; and
//! VLA.10's: Life's, the sound card's and Sand's rules over `self` writing the
//! rows their twins by addresses write, and two sibling verbs each keeping its
//! own place, in either order. VLA.8's functions and let-expand are held by the
//! golden alone, their meanings pinned by the reference's `TestFunctions`.

use vla_lang::expand::{expand_text, expand_text_given};
use vla_lang::form::Form;
use vla_lang::reader::read_forms;

const PRELUDE: &str = include_str!("../testdata/prelude.vla");
const CASES: &str = include_str!("../testdata/expand.txt");
const GOLDEN: &str = include_str!("../testdata/expand_golden.txt");

/// `ExpandReportFor`: the case's text, its trailing breaks dropped,
/// expanded to its fixpoint under the prelude, or its refusal. VLA.11: a
/// line of the case that begins `;door ` is a door's `(parameter word
/// value)` form, given before the case expands (`VlaSetParameters`); to the
/// reader it is a comment, so the case's lines count alike in both.
fn report_for(body: &str) -> String {
    let body = body.trim_end_matches('\n');
    let door: String = body
        .split('\n')
        .filter_map(|ln| ln.strip_prefix(";door "))
        .map(|f| format!("{f}\n"))
        .collect();
    match expand_text_given(body, PRELUDE, &door) {
        Ok((text, fired)) => {
            let text = text.replace("\r\n", "\n");
            let text = text.strip_suffix('\n').unwrap_or(&text);
            format!("EXPANDED\t{fired}\n{text}\n")
        }
        Err(e) => format!("REFUSED\t{}\t{}\n", e.id, e.text),
    }
}

/// `VlaWriteExpandGolden`'s loop: the lines before the first header are
/// ignored, and a case's lines are joined with a line break.
fn report(cases: &str) -> (String, usize) {
    let mut out = String::new();
    let mut header: Option<&str> = None;
    let mut body = String::new();
    let mut first = true;
    let mut count = 0;
    for ln in cases.split('\n').chain(std::iter::once("=== ")) {
        if ln.starts_with("=== ") {
            if let Some(h) = header {
                out.push_str(h);
                out.push('\n');
                out.push_str(&report_for(&body));
                count += 1;
            }
            header = Some(ln);
            body.clear();
            first = true;
        } else if header.is_some() {
            if !first {
                body.push('\n');
            }
            body.push_str(ln);
            first = false;
        }
    }
    (out, count)
}

/// A case's text, by its name in the fixture.
fn case_text(name: &str) -> String {
    let cases = CASES.replace("\r\n", "\n");
    let header = format!("=== {name}\n");
    let at = cases
        .find(&header)
        .unwrap_or_else(|| panic!("no case {name} in the fixture"))
        + header.len();
    let rest = &cases[at..];
    let end = rest.find("\n=== ").map_or(rest.len(), |e| e + 1);
    rest[..end].trim_end_matches('\n').to_string()
}

/// The rows an expansion writes, as Alonzo's pass reads them: every
/// `begin` flattened, an empty one writing nothing.
fn rows(text: &str) -> Vec<Form> {
    fn flatten(f: Form, out: &mut Vec<Form>) {
        match f {
            Form::List(l) if l.head_is("begin") => {
                for item in l.items.into_iter().skip(1) {
                    flatten(item, out);
                }
            }
            other => out.push(other),
        }
    }
    let mut out = Vec::new();
    for f in read_forms(text).expect("an expansion reads back") {
        flatten(f, &mut out);
    }
    out
}

#[test]
fn the_walker_and_its_loop_write_the_same_rows() {
    // The two records cannot be equal: the walker fires an application an
    // entry and one more, and its base case leaves a (begin); the loop
    // fires one. Their rows are what a cartridge holds.
    let (walked, walks) =
        expand_text(&case_text("cells-written-by-a-walk"), PRELUDE, true).unwrap();
    let (looped, loops) = expand_text(&case_text("cells-written-by-each"), PRELUDE, true).unwrap();
    assert_eq!((walks, loops), (4, 1));
    assert_ne!(walked, looped);
    let (walked, looped) = (rows(&walked), rows(&looped));
    assert_eq!(walked.len(), 3);
    assert_eq!(walked, looped);
}

#[test]
fn the_loop_by_names_writes_the_rows_the_loop_by_car_writes() {
    // VLA.16: the entry's parts named, (address value), where the loop of
    // one name read them as (car entry) and (car (cdr entry)). The records
    // are the same rows under one application each; only the docstrings
    // differ, which write no row.
    let (by_car, car_fired) =
        expand_text(&case_text("cells-written-by-each"), PRELUDE, true).unwrap();
    let (by_names, names_fired) =
        expand_text(&case_text("cells-written-by-names"), PRELUDE, true).unwrap();
    assert_eq!((car_fired, names_fired), (1, 1));
    assert_eq!(by_car, by_names);
    assert_eq!(rows(&by_names).len(), 3);
}

#[test]
fn the_stop_rule_by_names_writes_the_rows_its_twin_by_addresses_writes() {
    // The records differ: the names' case defines its words, an empty begin
    // where each stood, and fires a label's macro a word. Its rows are the
    // addresses' case's, Kairos's stop row last.
    let (named, _) = expand_text(&case_text("the-stop-rule-by-names"), PRELUDE, true).unwrap();
    let (addressed, _) =
        expand_text(&case_text("the-stop-rule-by-addresses"), PRELUDE, true).unwrap();
    assert_ne!(named, addressed);
    let (named, addressed) = (rows(&named), rows(&addressed));
    assert_eq!(named.len(), 8);
    assert_eq!(named, addressed);
    let kairos =
        read_forms("(formula \"State\" \"B12\" \"=IF(AND(State.last!B1=1,State!B9=1),1,0)\")")
            .unwrap();
    assert_eq!(named.last(), kairos.first());
}

#[test]
fn a_block_s_entries_are_told_apart_by_list_and_name_their_cells() {
    // VLA.15: a word whose text is its label, and a pair whose label is no
    // word, written as one block; the define each entry leaves names the
    // value beside its label, read in the form after.
    let (named, _) = expand_text(&case_text("names-from-words-and-pairs"), PRELUDE, true).unwrap();
    let want = read_forms(
        "(cell \"State\" \"A1\" \"phase\") (cell \"State\" \"A2\" \"stopped at\") \"=IF(State!B1=1,State!B2,0)\"",
    )
    .unwrap();
    assert_eq!(rows(&named), want);
}

#[test]
fn a_fill_and_a_count_at_a_word_write_the_rows_their_twins_by_addresses_write() {
    // VLA.15: the records differ by the define's empty begin and the `at`
    // applied; the rows are the same, Kairos's anchored reading and the
    // kit's count at a word through the first cell.
    for (by_words, by_addresses, row) in [
        (
            "a-fill-citing-a-word-anchored",
            "a-fill-citing-addresses-anchored",
            "(formula \"Gate\" \"A1:O1\" \"=IF(State!$B$12=1,State.last!$B$12,0)\")",
        ),
        (
            "a-count-at-a-word",
            "a-count-at-addresses",
            "(formula \"Tally\" \"B1:E10\" \"=Tally.last!B1+Input!B16\")",
        ),
    ] {
        let (named, _) = expand_text(&case_text(by_words), PRELUDE, true).unwrap();
        let (addressed, _) = expand_text(&case_text(by_addresses), PRELUDE, true).unwrap();
        assert_ne!(named, addressed, "{by_words}");
        let (named, addressed) = (rows(&named), rows(&addressed));
        assert_eq!(named, addressed, "{by_words}");
        assert_eq!(named, read_forms(row).unwrap(), "{by_words}");
    }
}

#[test]
fn a_put_by_its_pieces_in_two_orders_writes_the_rows_of_a_put_by_position() {
    // VLA.9: one call written in two orders is one record, since the pieces
    // are bound in the declaration's order and never the call's, and its
    // rows are the seven-parameter verb's, the kit's put-from.
    let (by_position, _) = expand_text(&case_text("a-put-by-position"), PRELUDE, true).unwrap();
    let (by_pieces, _) = expand_text(&case_text("a-put-by-pieces"), PRELUDE, true).unwrap();
    let (in_another_order, _) = expand_text(
        &case_text("a-put-by-pieces-in-another-order"),
        PRELUDE,
        true,
    )
    .unwrap();
    assert_eq!(by_pieces, in_another_order);
    let (by_position, by_pieces) = (rows(&by_position), rows(&by_pieces));
    assert_eq!(by_pieces.len(), 3);
    assert_eq!(by_pieces, by_position);
    let want = read_forms(
        "(cell \"Write\" \"A2\" \"Tower\") (formula \"Write\" \"B2\" \"=IF(Gate!A1,\\\"C3\\\",\\\"\\\")\") (formula \"Write\" \"C2\" \"=Gate!B1+1\")",
    )
    .unwrap();
    assert_eq!(by_pieces, want);
}

#[test]
fn a_rule_over_self_writes_the_row_its_twin_by_addresses_writes() {
    // VLA.10: the records differ by the macros applied; the rows are one, each
    // of the three the row its cartridge's source writes by addresses today.
    for (over_self, by_addresses, row) in [
        (
            "life-s-rule-over-self",
            "life-s-rule-by-addresses",
            "(formula \"Screen\" \"B2:LG199\" \"=IF(OR(SUM(Screen.last!A1:C3)-Screen.last!B2=3,AND(Screen.last!B2=1,SUM(Screen.last!A1:C3)-Screen.last!B2=2)),1,0)\")",
        ),
        (
            "the-sound-card-s-rule-over-self",
            "the-sound-card-s-rule-by-addresses",
            "(formula \"Screen\" \"A2:AV24\" \"=Screen.last!A1\")",
        ),
        (
            "sand-s-first-diagonal-over-self",
            "sand-s-first-diagonal-by-addresses",
            "(formula \"Stay\" \"C2:LF199\" \"=AND(Side!D3=0,Screen.last!D2<2)\")",
        ),
    ] {
        let (written, _) = expand_text(&case_text(over_self), PRELUDE, true).unwrap();
        let (addressed, _) = expand_text(&case_text(by_addresses), PRELUDE, true).unwrap();
        assert_eq!(rows(&written), rows(&addressed), "{over_self}");
        assert_eq!(rows(&written), read_forms(row).unwrap(), "{over_self}");
    }
}

#[test]
fn two_sibling_verbs_each_keep_their_own_place_in_either_order() {
    // VLA.10, LISTOPS-CONFLUENCE's proof for the binding: swapping the two
    // verbs swaps their rows and changes neither, though a begin a macro made
    // expands its last form first, so the second row is written before the
    // first in each.
    let (forward, _) = expand_text(&case_text("two-siblings"), PRELUDE, true).unwrap();
    let (reversed, _) =
        expand_text(&case_text("two-siblings-in-the-other-order"), PRELUDE, true).unwrap();
    let (mut forward, reversed) = (rows(&forward), rows(&reversed));
    assert_eq!(forward.len(), 2);
    assert_eq!(
        forward[0],
        read_forms("(formula \"A\" \"B2\" \"=A.last!B2\")").unwrap()[0]
    );
    forward.reverse();
    assert_eq!(forward, reversed);
}

/// The port's own report of the fixture, written where `VLA_EXPAND_OUT` names
/// a file, CRLF as the reference writes the golden: the prediction a new
/// writing of the golden is compared with (`git diff --no-index`), since the
/// reference's file is the one that decides and the port's is its witness.
/// Unset, nothing is written.
fn write_the_port_s_report(got: &str) {
    if let Some(out) = std::env::var_os("VLA_EXPAND_OUT") {
        std::fs::write(&out, got.replace('\n', "\r\n"))
            .unwrap_or_else(|e| panic!("{}: {e}", out.to_string_lossy()));
    }
}

#[test]
fn the_expand_golden_is_reproduced() {
    let want = GOLDEN.replace("\r\n", "\n");
    let (got, count) = report(&CASES.replace("\r\n", "\n"));
    write_the_port_s_report(&got);
    assert!(count >= 761, "only {count} cases in the expand fixture");
    if got != want {
        let (g, w): (Vec<&str>, Vec<&str>) = (got.lines().collect(), want.lines().collect());
        let at = (0..g.len().max(w.len()))
            .find(|&i| g.get(i) != w.get(i))
            .unwrap_or(0);
        panic!(
            "the port differs from the expand golden at line {}:\n  port:   {:?}\n  golden: {:?}",
            at + 1,
            g.get(at),
            w.get(at)
        );
    }
}
