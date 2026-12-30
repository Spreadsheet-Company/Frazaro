//! The act seam, and the control, its first arm (AXM.2; docs/SINGULARITY.md,
//! Stage 1.1), ported from VLA_SentenceEngine.bas: `RowAct`, `ParseControl`
//! and what stands under it.
//!
//! A sentence is one of four acts, and which one is read from its tokens
//! before a word of it is parsed (`row_act`): a question ends with `?`; a
//! control says `must` or `should` as a bare word, anywhere; a topic line
//! ends its row with `:` and opens no block; every other sentence is a
//! directive, the whole grammar before this item, read by the code that
//! read it. `parse_stmt` asks the seam once and dispatches on its answer
//! alone, so each later act is one arm there and never a second way in.
//!
//! The control is the first arm. `Cell B9 must equal cell C4.` is a value,
//! `must` or `should`, one of the comparisons a condition makes
//! (`expr::COMPARISONS`, said after the modal by `expr::after_modal`) and
//! its value; `Column G should not contain "Unpaid".` is a range or a
//! column searched for a text. A control stands on a row of its own at the
//! top of a program. It is translated to forms the language has: each side
//! read once into a name of the engine's own, the condition over the two
//! names, and one call of the runtime's `vlacontrol`, handed the row's
//! line, the modal, the comparison as a condition says it, whether it
//! holds, and the two sides. Two values are compared only where each is
//! one value a comparison can take (`vlacomparable`): an error value, a
//! cell that shows `#N/A`, would stop the run inside the comparison, so
//! the control is recorded as not checked instead (`vlacontrolunchecked`).
//! A control reports and never steers: nothing in its translation stops,
//! and it branches on nothing but that.

use super::expr::{after_modal, find_in_place, found_cond, Comparison, COMPARISONS};
use super::matcher::{add_keyed, render_tok, Parser};
use super::tokenize::PARA_TOK;
use crate::messages::{raise, Refusal};

/// What a sentence is.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Act {
    /// An instruction: the first gear's whole grammar.
    Directive,
    /// What must or should be true.
    Control,
    /// A sentence that ends with a question mark.
    Question,
    /// A row that ends with a colon and opens no block.
    Topic,
}

/// VBA `IsModalWord`: the two words that make a sentence a control. Neither
/// is a name.
pub(super) fn is_modal(t: &str) -> bool {
    t == "must" || t == "should"
}

/// The words a block's first line begins with, the engine's own and no
/// phrasebook's: a row that ends with a colon begins with one, and a
/// second reading reads a sentence's misspelled first word as one (LE.12).
pub(super) const OPENERS: [&str; 9] = [
    "if",
    "otherwise",
    "repeat",
    "count",
    "while",
    "for",
    "try",
    "when",
    "to",
];

/// VBA `OpensBlock`: whether a word is one of [`OPENERS`].
fn opens_block(t: &str) -> bool {
    OPENERS.contains(&t)
}

/// VBA `IsSheetWord`: the three words a sheet is said with.
fn is_sheet_word(t: &str) -> bool {
    matches!(t, "sheet" | "tab" | "worksheet")
}

/// VBA `IsQuotedSheetCell`: the token of a reference on a sheet named in
/// quotes, `'Q1 Data'!B9`, which the tokenizer tags as a text.
fn is_quoted_sheet_cell(t: &str) -> bool {
    t.starts_with("\"'") && t[2..].contains("'!")
}

/// The names a control reads its two sides into, under the engine's own
/// prefix, which no name a person writes may begin with.
pub(super) const CONTROL_LEFT: &str = "vla-control-left";
pub(super) const CONTROL_RIGHT: &str = "vla-control-right";
/// The name the difference a control allows is read into (AXM.14, slice 2),
/// declared only in a program that has such a control.
pub(super) const CONTROL_ALLOWED: &str = "vla-control-allowed";

/// A control read: its two sides, the comparison as a condition says it,
/// and the condition over the two names.
struct Checked {
    /// The forms that read the two sides into their names, in order.
    reads: String,
    said: String,
    cond: String,
    /// Whether the condition compares the two values themselves, so that
    /// an error value in either would stop the run inside it.
    compares: bool,
    /// The difference allowed, as it is read into `CONTROL_ALLOWED` and
    /// handed to `VlaControlWithin`, where the control allows one (AXM.14,
    /// slice 2); the condition is then empty.
    within: Option<String>,
    /// The position after the control's last value.
    end: usize,
}

/// VBA `IsVagueWord` (AXM.14, slice 2): a word that allows a difference and
/// names no number. A tolerance is a number, so a control that says one of
/// these is refused by name.
fn is_vague_word(t: &str) -> bool {
    matches!(t, "roughly" | "approximately" | "about" | "around")
}

/// VBA `WholePercent` (AXM.14, slice 2): the percent a value's form says,
/// where the whole form is one percent: `(/ 5 100)` gives `5`, and
/// `(/ (range "d1") 100)` its range. `None` where the form is anything
/// else, `(+ 2 (/ 5 100))`.
fn whole_percent(form: &str) -> Option<&str> {
    let inner = form.strip_prefix("(/ ")?.strip_suffix(" 100)")?;
    is_one_form(inner).then_some(inner)
}

/// VBA `IsOneForm` (AXM.14, slice 2): whether a text is one VLA form and
/// nothing after it: a list from its opening parenthesis to the one that
/// closes it, a text in quotes, or a word or a number with no space in it.
/// A text in quotes is read as the reader reads it, `\"` and `\\` being
/// escapes.
fn is_one_form(s: &str) -> bool {
    if s.is_empty() {
        return false;
    }
    let chars: Vec<char> = s.chars().collect();
    let last = chars.len() - 1;
    let mut depth = 0i32;
    let mut in_text = false;
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        if in_text {
            if c == '\\' {
                i += 1;
            } else if c == '"' {
                in_text = false;
                if depth == 0 {
                    return i == last;
                }
            }
        } else if c == '"' {
            in_text = true;
        } else if c == '(' {
            depth += 1;
        } else if c == ')' {
            depth -= 1;
            if depth <= 0 {
                return depth == 0 && i == last;
            }
        } else if depth == 0 && c == ' ' {
            return false;
        }
        i += 1;
    }
    depth == 0 && !in_text
}

impl<'g> Parser<'g> {
    /// VBA `RowAct` (AXM.2): what the sentence at pos is, from its tokens
    /// alone. A raw VLA form is a statement of the first gear.
    pub(super) fn row_act(&self, pos: usize) -> Act {
        if self.tok(pos).starts_with('(') {
            return Act::Directive;
        }
        let mut modal = false;
        let mut ends_row_with_colon = false;
        let mut i = pos;
        loop {
            let t = self.tok(i);
            if t.is_empty() || t == PARA_TOK || t == "." {
                break;
            }
            if t == "?" {
                return Act::Question;
            }
            if t == ":" && self.colon_ends_row(i) {
                ends_row_with_colon = true;
                break;
            }
            if is_modal(t) {
                modal = true;
            }
            i += 1;
        }
        if modal {
            Act::Control
        } else if ends_row_with_colon && !opens_block(self.tok(pos)) {
            Act::Topic
        } else {
            Act::Directive
        }
    }

    /// VBA `ColonEndsRow`: a colon with nothing after it on its line. A
    /// colon inside a row ("Open the file c: reports.") ends nothing.
    fn colon_ends_row(&self, i: usize) -> bool {
        let next = self.tok(i + 1);
        next.is_empty() || next == PARA_TOK || self.toks.line_at(i + 1) > self.toks.line_at(i)
    }

    /// VBA `RefuseQuestion`: a question's arm has not shipped.
    pub(super) fn refuse_question(&mut self, pos: usize) -> Refusal {
        self.claim("a question");
        let sentence = self.render_sentence_at(pos);
        let loc = self.line_tag(pos);
        raise(
            "english-act-question",
            &[("sentence", &sentence), ("loc", &loc)],
        )
    }

    /// VBA `RefuseTopic`: a topic line's arm has not shipped.
    pub(super) fn refuse_topic(&mut self, pos: usize) -> Refusal {
        self.claim("a topic line");
        let sentence = self.render_sentence_at(pos);
        let loc = self.line_tag(pos);
        raise(
            "english-act-topic",
            &[("sentence", &sentence), ("loc", &loc)],
        )
    }

    /// VBA `ParseControl`: one control from pos, as VLA text. `top` says the
    /// sentence stands at the top of a program, where alone a control may.
    pub(super) fn parse_control(
        &mut self,
        pos: &mut usize,
        pad: &str,
        top: bool,
    ) -> Result<String, Refusal> {
        self.claim("a control");
        let start = *pos;
        let mut m = start;
        while !is_modal(self.tok(m)) {
            m += 1;
        }
        let modal = self.tok(m).to_string();
        let sentence = self.render_sentence_at(start);
        // A control stands alone: not in a block or an action's body, and
        // not after an opener's comma or colon on its own row.
        let after_opener =
            opens_block(self.tok(start)) && (start..m).any(|i| matches!(self.tok(i), "," | ":"));
        if !top || after_opener {
            let loc = self.line_tag(m);
            return Err(raise(
                "english-control-not-alone",
                &[("sentence", &sentence), ("modal", &modal), ("loc", &loc)],
            ));
        }
        // A cell on a sheet named in quotes, 'Q1 Data'!B9, is a text where
        // a value is read (the tokenizer's B5.3), so a control over one
        // would compare its words: refused, never read.
        let mut i = start;
        loop {
            let t = self.tok(i).to_string();
            if t.is_empty() || t == "." || t == PARA_TOK {
                break;
            }
            if is_quoted_sheet_cell(&t) {
                let loc = self.line_tag(i);
                return Err(raise(
                    "english-control-quoted-sheet",
                    &[("sentence", &sentence), ("ref", &t[1..]), ("loc", &loc)],
                ));
            }
            i += 1;
        }
        let checked = match self.control_of_a_place(start, m, &modal, &sentence)? {
            Some(c) => c,
            None => self.control_of_a_value(start, m, &modal, &sentence)?,
        };
        let p = checked.end;
        if self.tok(p) != "." {
            return Err(self.refuse_control_end(p, &modal, &sentence));
        }
        *pos = p + 1;
        // The two names are the program's, declared once with its others.
        add_keyed(&mut self.assigned, CONTROL_LEFT);
        add_keyed(&mut self.assigned, CONTROL_RIGHT);
        let row = format!("{} \"{modal}\" \"{}\"", self.cur_line, checked.said);
        let sides = format!("{CONTROL_LEFT} {CONTROL_RIGHT}");
        let call = format!("(vlacontrol {row} {} {sides})", checked.cond);
        let judged = if let Some(allowed) = &checked.within {
            // AXM.14 (slice 2): a difference allowed is read into a name
            // of its own, as the two values are, so that a cell is handed
            // on as what it holds; and the control is one call, which says
            // for itself whether its three values are numbers.
            add_keyed(&mut self.assigned, CONTROL_ALLOWED);
            format!(
                "(set! {CONTROL_ALLOWED} {allowed}) (vlacontrolwithin {row} {sides} {CONTROL_ALLOWED})"
            )
        } else if checked.compares {
            format!(
                "(if (vlacomparable {sides}) (then {call}) (else (vlacontrolunchecked {row} {sides})))"
            )
        } else {
            call
        };
        Ok(format!("{pad}(begin {} {judged})", checked.reads))
    }

    /// VBA `ControlOfAPlace`: "range A1:D50 must contain x", "column G
    /// should not contain x": the place searched once, the row found on the
    /// left and the text sought on the right. `None` where the sentence
    /// does not begin with a range or a column and its reference.
    fn control_of_a_place(
        &mut self,
        start: usize,
        m: usize,
        modal: &str,
        sentence: &str,
    ) -> Result<Option<Checked>, Refusal> {
        let kind = self.tok(start).to_string();
        if kind != "range" && kind != "column" {
            return Ok(None);
        }
        let mut p = start + 1;
        let mut reference = String::new();
        if !self.match_ref_token(&kind, &mut p, &mut reference) || p != m {
            return Ok(None);
        }
        p = m + 1;
        let negated = if self.match_words(&mut p, &after_modal("does not contain")) {
            true
        } else if self.match_words(&mut p, &after_modal("contains")) {
            false
        } else {
            let expected = format!("'contain' or 'not contain' after '{modal}'");
            return Err(self.refuse_control_shape(p, modal, sentence, &expected));
        };
        let Some(r) = self.parse_expr(&mut p)? else {
            let expected = "a value to look for".to_string();
            return Err(self.refuse_control_shape(p, modal, sentence, &expected));
        };
        let found = find_in_place(&kind, &reference, CONTROL_RIGHT);
        let said = if negated {
            format!("{kind} does not contain")
        } else {
            format!("{kind} contains")
        };
        Ok(Some(Checked {
            reads: format!("(set! {CONTROL_RIGHT} {r}) (set! {CONTROL_LEFT} {found})"),
            said,
            cond: found_cond(negated, CONTROL_LEFT),
            // The search reads its text as text and gives a row's number.
            compares: false,
            within: None,
            end: p,
        }))
    }

    /// VBA `ControlOfAValue`: a value, the modal, a comparison and its
    /// value. The comparison is written as a condition writes it (AXM.14,
    /// `Comparison::form`): two numbers are compared as a cell's formula
    /// compares them. Or (slice 2) a value, the modal, "be within",
    /// the difference allowed, "of" and a value (`control_within`).
    fn control_of_a_value(
        &mut self,
        start: usize,
        m: usize,
        modal: &str,
        sentence: &str,
    ) -> Result<Checked, Refusal> {
        let mut p = start;
        let l = match self.parse_expr(&mut p)? {
            Some(l) if p == m => l,
            _ => return Err(self.refuse_control_subject(start, m, p, modal, sentence)),
        };
        p = m + 1;
        let negated = self.tok(p) == "not";
        if negated {
            p += 1;
        }
        // AXM.14 (slice 2): a difference allowed is said one way, "be
        // within 5 of" or "be within 5% of". "within" anywhere else, and a
        // word that allows a difference and names no number, are refused
        // by name.
        if self.tok(p) == "be" && self.tok(p + 1) == "within" {
            return self.control_within(l, m, p, negated, modal, sentence);
        }
        if self.tok(p) == "within" || is_vague_word(self.tok(p)) {
            return Err(self.refuse_control_tolerance(p, sentence));
        }
        if self.tok(p) == "be" && is_vague_word(self.tok(p + 1)) {
            return Err(self.refuse_control_tolerance(p + 1, sentence));
        }
        // The comparison as it stands after the modal, the ones that say no
        // "not" of their own, in the table's order.
        let mut positive: Option<&Comparison> = None;
        for c in COMPARISONS {
            let phrase = c.after_modal();
            if !phrase.starts_with("not ") && self.match_words(&mut p, &phrase) {
                positive = Some(c);
                break;
            }
        }
        let Some(positive) = positive else {
            let expected = if negated {
                format!("a comparison after '{modal} not'")
            } else {
                format!("a comparison after '{modal}'")
            };
            return Err(self.refuse_control_shape(p, modal, sentence, &expected));
        };
        // "not" is said only where a condition says it: the comparison
        // whose phrase after the modal is "not" and the positive one's.
        let c = if negated {
            let phrase = format!("not {}", positive.after_modal());
            match COMPARISONS.iter().find(|c| c.after_modal() == phrase) {
                Some(c) => c,
                None => {
                    let loc = self.line_tag(m);
                    return Err(raise(
                        "english-control-negation",
                        &[
                            ("sentence", sentence),
                            ("modal", modal),
                            ("phrase", &positive.after_modal()),
                            ("loc", &loc),
                        ],
                    ));
                }
            }
        } else {
            positive
        };
        let r = if c.alone() {
            "\"\"".to_string()
        } else {
            if is_vague_word(self.tok(p)) {
                return Err(self.refuse_control_tolerance(p, sentence));
            }
            match self.parse_expr(&mut p)? {
                Some(r) => r,
                None => {
                    let expected = format!("a value after '{modal} {}'", c.after_modal());
                    return Err(self.refuse_control_shape(p, modal, sentence, &expected));
                }
            }
        };
        Ok(Checked {
            reads: format!("(set! {CONTROL_LEFT} {l}) (set! {CONTROL_RIGHT} {r})"),
            said: c.said.to_string(),
            cond: c.form(CONTROL_LEFT, CONTROL_RIGHT),
            compares: true,
            within: None,
            end: p,
        })
    }

    /// VBA `ControlWithin` (AXM.14, slice 2): "be within 5 of cell C4", "be
    /// within 5% of cell C4": the difference allowed, the word "of", and
    /// the value the first is held near. `be` stands at "be"; `l` is the
    /// value before the modal. The difference is handed to
    /// `VlaControlWithin` as it was written, and for a percent the percent
    /// itself, `said` telling which.
    fn control_within(
        &mut self,
        l: String,
        m: usize,
        be: usize,
        negated: bool,
        modal: &str,
        sentence: &str,
    ) -> Result<Checked, Refusal> {
        if negated {
            let loc = self.line_tag(m);
            return Err(raise(
                "english-control-negation",
                &[
                    ("sentence", sentence),
                    ("modal", modal),
                    ("phrase", "be within"),
                    ("loc", &loc),
                ],
            ));
        }
        let mut p = be + 2;
        // "within of cell C4": the difference is missing, and "of" is no
        // name for it.
        let amount = if self.tok(p) == "of" {
            None
        } else {
            self.parse_expr(&mut p)?
        };
        let Some(amount) = amount else {
            let expected = "the difference allowed after 'within', a number or a percent";
            return Err(self.refuse_control_shape(p, modal, sentence, expected));
        };
        if self.tok(p) != "of" {
            let expected = "'of' after the difference allowed";
            return Err(self.refuse_control_shape(p, modal, sentence, expected));
        }
        // A value says a part in a hundred its own way, "5%" or "5
        // percent" (`parse_prim`). Said last, it is a percent of the value
        // after "of", and then it is the whole of the difference allowed:
        // "2 plus 5%" is refused, since it could be read two ways.
        let (said, allowed) = if matches!(self.tok(p - 1), "%" | "percent") {
            match whole_percent(&amount) {
                Some(percent) => ("is within percent of", percent.to_string()),
                None => {
                    let expected =
                        "a percent that is the whole of the difference allowed, as in 'within 5% of'";
                    let found = format!("'{}'", self.render_tokens(be + 2, p - 1));
                    return Err(self.refuse_control_shape_found(
                        be + 2,
                        modal,
                        sentence,
                        expected,
                        &found,
                    ));
                }
            }
        } else {
            ("is within", amount)
        };
        p += 1;
        let Some(r) = self.parse_expr(&mut p)? else {
            return Err(self.refuse_control_shape(p, modal, sentence, "a value after 'of'"));
        };
        Ok(Checked {
            reads: format!("(set! {CONTROL_LEFT} {l}) (set! {CONTROL_RIGHT} {r})"),
            said: said.to_string(),
            cond: String::new(),
            compares: false,
            within: Some(allowed),
            end: p,
        })
    }

    /// VBA `RefuseControlSubject`: why no value stands before the modal:
    /// many cells at once, a cell said with "of sheet", two things joined,
    /// or no value at all.
    fn refuse_control_subject(
        &mut self,
        start: usize,
        m: usize,
        _p: usize,
        modal: &str,
        sentence: &str,
    ) -> Refusal {
        let first = self.tok(start).to_string();
        let many = matches!(
            first.as_str(),
            "no" | "every" | "each" | "all" | "any" | "some" | "exactly"
        ) || (first == "at" && matches!(self.tok(start + 1), "most" | "least"));
        if many {
            let word = if first == "at" {
                format!("at {}", self.tok(start + 1))
            } else {
                first
            };
            let loc = self.line_tag(start);
            return raise(
                "english-control-quantified",
                &[("sentence", sentence), ("word", &word), ("loc", &loc)],
            );
        }
        if (start..m).any(|i| self.tok(i) == "of" && is_sheet_word(self.tok(i + 1))) {
            return self.refuse_control_of_sheet(start, sentence);
        }
        if let Some(i) = (start..m).find(|&i| matches!(self.tok(i), "and" | "or")) {
            return self.refuse_control_joined(i, sentence);
        }
        let expected = format!("a value before '{modal}'");
        let found = if m > start {
            format!("'{}'", self.render_tokens(start, m - 1))
        } else {
            "nothing".to_string()
        };
        self.refuse_control_shape_found(start, modal, sentence, &expected, &found)
    }

    /// VBA `RefuseControlEnd`: what stands where the control should end.
    fn refuse_control_end(&mut self, p: usize, modal: &str, sentence: &str) -> Refusal {
        let t = self.tok(p).to_string();
        if t == "and" || t == "or" {
            return self.refuse_control_joined(p, sentence);
        }
        if t == "within" {
            return self.refuse_control_tolerance(p, sentence);
        }
        if t == "of" && is_sheet_word(self.tok(p + 1)) {
            return self.refuse_control_of_sheet(p, sentence);
        }
        self.refuse_control_shape(p, modal, sentence, "the end of the sentence")
    }

    /// VBA `RefuseControlTolerance`: a difference allowed that is not said
    /// as "be within 5 of": "within" out of its place, or a word that
    /// allows a difference and names no number. `p` stands at the word.
    fn refuse_control_tolerance(&mut self, p: usize, sentence: &str) -> Refusal {
        let word = self.tok(p).to_string();
        let loc = self.line_tag(p);
        raise(
            "english-control-tolerance",
            &[("sentence", sentence), ("word", &word), ("loc", &loc)],
        )
    }

    /// VBA `RefuseControlOfSheet`: a cell said with "of sheet".
    fn refuse_control_of_sheet(&mut self, p: usize, sentence: &str) -> Refusal {
        let loc = self.line_tag(p);
        raise(
            "english-control-of-sheet",
            &[("sentence", sentence), ("loc", &loc)],
        )
    }

    /// VBA `RefuseControlJoined`: two checks joined by "and" or "or".
    fn refuse_control_joined(&mut self, p: usize, sentence: &str) -> Refusal {
        let word = self.tok(p).to_string();
        let loc = self.line_tag(p);
        raise(
            "english-control-joined",
            &[("sentence", sentence), ("word", &word), ("loc", &loc)],
        )
    }

    /// VBA `RefuseControlShape`: the control's shape, what was expected at
    /// p and what stands there.
    fn refuse_control_shape(
        &mut self,
        p: usize,
        modal: &str,
        sentence: &str,
        expected: &str,
    ) -> Refusal {
        let t = self.tok(p);
        let found = if t.is_empty() || t == "." || t == PARA_TOK {
            "the end of the sentence".to_string()
        } else {
            format!("'{}'", render_tok(t))
        };
        self.refuse_control_shape_found(p, modal, sentence, expected, &found)
    }

    fn refuse_control_shape_found(
        &mut self,
        p: usize,
        modal: &str,
        sentence: &str,
        expected: &str,
        found: &str,
    ) -> Refusal {
        let loc = self.line_tag(p);
        raise(
            "english-control-shape",
            &[
                ("sentence", sentence),
                ("modal", modal),
                ("expected", expected),
                ("found", found),
                ("loc", &loc),
            ],
        )
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::english::tokenize::tokenize;
    use crate::english::Grammar;

    const PRELUDE: &str = include_str!("../../../scripts/prelude.vla");
    const ENGLISH: &str = include_str!("../../../scripts/polyglotta/english.vla");

    fn english() -> Grammar {
        let mut g = Grammar::new(PRELUDE);
        g.load_vocabulary_text(ENGLISH, "english.vla").unwrap();
        g
    }

    fn act_of(g: &Grammar, text: &str) -> Act {
        let mut p = Parser::new(g);
        p.set_tokens(tokenize(text).unwrap());
        p.row_act(1)
    }

    /// A control over a place: the reads, then the one call.
    fn control(reads: &str, modal: &str, said: &str, cond: &str) -> String {
        format!(
            "(begin {reads} (vlacontrol 0 \"{modal}\" \"{said}\" {cond} vla-control-left vla-control-right))"
        )
    }

    /// A control over two values: the reads, then the call where the two
    /// can be compared, and the record that they could not be otherwise.
    fn compared(reads: &str, modal: &str, said: &str, cond: &str) -> String {
        let row = format!("0 \"{modal}\" \"{said}\"");
        let sides = "vla-control-left vla-control-right";
        format!(
            "(begin {reads} (if (vlacomparable {sides}) (then (vlacontrol {row} {cond} {sides})) (else (vlacontrolunchecked {row} {sides}))))"
        )
    }

    fn of_values(l: &str, r: &str) -> String {
        format!("(set! vla-control-left {l}) (set! vla-control-right {r})")
    }

    #[test]
    fn the_seam_reads_an_act_from_its_tokens() {
        let g = english();
        // A directive is every sentence the first gear reads, whatever ends it.
        assert_eq!(act_of(&g, "Put 5 into cell A1."), Act::Directive);
        assert_eq!(act_of(&g, "Show total!"), Act::Directive);
        assert_eq!(act_of(&g, "If total is 5:\nLog 1.\nDone."), Act::Directive);
        assert_eq!(act_of(&g, "To greet:\nLog 1."), Act::Directive);
        assert_eq!(act_of(&g, "Otherwise:\nLog 1."), Act::Directive);
        // A colon inside a row ends nothing.
        assert_eq!(act_of(&g, "Open the file c: reports."), Act::Directive);
        assert_eq!(act_of(&g, "If total is 5: log 1. Done."), Act::Directive);
        // The two words in quotes, or as part of a longer word, are no modal.
        assert_eq!(act_of(&g, "Log \"you must go\"."), Act::Directive);
        assert_eq!(act_of(&g, "Set must-have to 5."), Act::Directive);
        // A raw form is a statement of its own, whatever its words and
        // whatever the row under it says.
        assert_eq!(
            act_of(&g, "(set! must 5)\nCell A1 must be 5."),
            Act::Directive
        );
        // A control says must or should, anywhere before its end.
        assert_eq!(act_of(&g, "Cell B9 must equal cell C4."), Act::Control);
        assert_eq!(act_of(&g, "Cell B9 should be empty."), Act::Control);
        assert_eq!(act_of(&g, "Set must to 5."), Act::Control);
        assert_eq!(act_of(&g, "To must:\nLog 1."), Act::Control);
        assert_eq!(
            act_of(&g, "If total is 5, cell A1 must be 6."),
            Act::Control
        );
        // A block's first row is read alone; the control under it is the
        // block's sentence.
        assert_eq!(
            act_of(&g, "If total is 5:\nCell A1 must be 6.\nDone."),
            Act::Directive
        );
        // A question ends with a question mark, a modal in it or not.
        assert_eq!(act_of(&g, "Is cell A1 empty?"), Act::Question);
        assert_eq!(act_of(&g, "Should cell A1 be empty?"), Act::Question);
        assert_eq!(act_of(&g, "Show cell A1?"), Act::Question);
        // A topic line ends its row with a colon and opens no block.
        assert_eq!(act_of(&g, "About sheet Invoices:"), Act::Topic);
        assert_eq!(act_of(&g, "About sheet Invoices:\nLog 1."), Act::Topic);
        assert_eq!(act_of(&g, "Log 1:"), Act::Topic);
    }

    #[test]
    fn a_control_reads_as_the_reference_reads_it() {
        let g = english();
        let t = |s: &str| {
            g.translate_sentence(s)
                .unwrap_or_else(|e| panic!("{s}: {}", e.text))
        };
        assert_eq!(
            t("Cell B9 must equal cell C4."),
            compared(
                &of_values("(range \"b9\")", "(range \"c4\")"),
                "must",
                "equals",
                "(= (vlacompare vla-control-left vla-control-right) 0)"
            )
        );
        assert_eq!(
            t("Cell B9 should be at least 0."),
            compared(
                &of_values("(range \"b9\")", "0"),
                "should",
                "is at least",
                "(>= (vlacompare vla-control-left vla-control-right) 0)"
            )
        );
        // A comparison that takes no value: the right side is the empty text.
        assert_eq!(
            t("Cell D2 must not be empty."),
            compared(
                &of_values("(range \"d2\")", "\"\""),
                "must",
                "is not empty",
                "(not (blank? vla-control-left))"
            )
        );
        // The subject is any value: a name, a function phrase, a bare cell,
        // a cell on another sheet as Excel says it.
        assert_eq!(
            t("Total must be 5."),
            compared(
                &of_values("total", "5"),
                "must",
                "is",
                "(= (vlacompare vla-control-left vla-control-right) 0)"
            )
        );
        assert_eq!(
            t("Sum of range F2:F100 must equal cell F101."),
            compared(
                &of_values("(sum-of (range \"f2:f100\"))", "(range \"f101\")"),
                "must",
                "equals",
                "(= (vlacompare vla-control-left vla-control-right) 0)"
            )
        );
        assert_eq!(
            t("Summary!B9 must equal GL!C4."),
            compared(
                &of_values("(range \"summary!b9\")", "(range \"gl!c4\")"),
                "must",
                "equals",
                "(= (vlacompare vla-control-left vla-control-right) 0)"
            )
        );
        // A range or a column searched for a text: the text read first, the
        // row it is found on the left side.
        assert_eq!(
            t("Column G should not contain \"Unpaid\"."),
            control(
                "(set! vla-control-right \"Unpaid\") (set! vla-control-left (vlafindtext (columns \"g\") vla-control-right \"row\"))",
                "should",
                "column does not contain",
                "(zero? vla-control-left)"
            )
        );
        assert_eq!(
            t("Range A1:D50 must contain \"Total\"."),
            control(
                "(set! vla-control-right \"Total\") (set! vla-control-left (vlafindtext (range \"a1:d50\") vla-control-right \"row\"))",
                "must",
                "range contains",
                "(positive? vla-control-left)"
            )
        );
    }

    /// The law of the one table: a comparison a condition makes, a control
    /// makes, an idiom to the same condition and an operator to the same
    /// operator over the order a cell's formula holds (AXM.14), and the
    /// twenty are twenty after a modal too.
    #[test]
    fn every_comparison_a_condition_makes_a_control_makes() {
        let g = english();
        assert_eq!(COMPARISONS.len(), 20);
        let mut said_after: Vec<String> = Vec::new();
        for c in COMPARISONS {
            let phrase = c.after_modal();
            assert!(!said_after.contains(&phrase), "'{phrase}' is said twice");
            said_after.push(phrase.clone());
            let value = if c.alone() { "" } else { " 5" };
            let under_if = g
                .translate_sentence(&format!("If cell A1 {}{value}, log 1.", c.said))
                .unwrap_or_else(|e| panic!("If ... {}: {}", c.said, e.text));
            let r = if c.alone() { "" } else { "5" };
            assert_eq!(
                under_if,
                format!(
                    "(if {} (then (debug-print 1)))",
                    c.form("(range \"a1\")", r)
                ),
                "{}",
                c.said
            );
            for modal in ["must", "should"] {
                let got = g
                    .translate_sentence(&format!("Cell A1 {modal} {phrase}{value}."))
                    .unwrap_or_else(|e| panic!("{modal} {phrase}: {}", e.text));
                let right = if c.alone() { "\"\"" } else { "5" };
                assert_eq!(
                    got,
                    compared(
                        &of_values("(range \"a1\")", right),
                        modal,
                        c.said,
                        &c.form(CONTROL_LEFT, CONTROL_RIGHT)
                    ),
                    "{modal} {phrase}"
                );
            }
        }
        assert_eq!(after_modal("is not empty"), "not be empty");
        assert_eq!(after_modal("does not contain"), "not contain");
        assert_eq!(after_modal("starts with"), "start with");
        assert_eq!(after_modal("equals"), "equal");
        assert_eq!(after_modal("is"), "be");
    }

    /// AXM.14: one of the six operators is asked of the order a cell's
    /// formula holds of the two values, the runtime's `VlaCompare`, and an
    /// idiom is its own form; in a control from the first slice, and in an
    /// `If`, a `While` and an `Until` from the third.
    #[test]
    fn an_operator_compares_as_a_cell_does() {
        let said_as = |said: &str| {
            let c = COMPARISONS.iter().find(|c| c.said == said).unwrap();
            c.form("l", "r")
        };
        for (said, op) in [
            ("equals", "="),
            ("is", "="),
            ("is not", "<>"),
            ("is at least", ">="),
            ("is at most", "<="),
            ("is more than", ">"),
            ("is less than", "<"),
        ] {
            assert_eq!(
                said_as(said),
                format!("({op} (vlacompare l r) 0)"),
                "{said}"
            );
        }
        assert_eq!(
            said_as("contains"),
            "(positive? (instr 1 l r vbtextcompare))"
        );
        // Every operator's row, and no idiom's.
        for c in COMPARISONS {
            let through = c.form("l", "r").contains("(vlacompare l r)");
            assert_eq!(through, !c.op.is_empty(), "{}", c.said);
        }
        // A condition wherever one is read: an If and its Otherwise if, a
        // While, an Until, and two joined by a word.
        let g = english();
        for (sentence, form) in [
            (
                "If cell A1 equals 5, log 1.",
                "(if (= (vlacompare (range \"a1\") 5) 0) (then (debug-print 1)))",
            ),
            (
                "If cell A1 is at most cell B1 and cell C1 is not \"paid\", log 1.",
                "(if (and (<= (vlacompare (range \"a1\") (range \"b1\")) 0) \
                 (<> (vlacompare (range \"c1\") \"paid\") 0)) (then (debug-print 1)))",
            ),
        ] {
            assert_eq!(g.translate_sentence(sentence).unwrap(), form, "{sentence}");
        }
    }

    /// AXM.14 (slice 2): a control that allows a difference is one call of
    /// the runtime's `VlaControlWithin`, handed the two values and the
    /// difference as it was written; a percent said last is the percent
    /// itself, a percent of the value after "of".
    #[test]
    fn a_control_allows_a_difference() {
        let g = english();
        let t = |s: &str| {
            g.translate_sentence(s)
                .unwrap_or_else(|e| panic!("{s}: {}", e.text))
        };
        let within = |reads: &str, modal: &str, said: &str, allowed: &str| {
            format!(
                "(begin {reads} (set! vla-control-allowed {allowed}) (vlacontrolwithin 0 \"{modal}\" \"{said}\" vla-control-left vla-control-right vla-control-allowed))"
            )
        };
        let cells = of_values("(range \"b9\")", "(range \"c4\")");
        assert_eq!(
            t("Cell B9 must be within 5 of cell C4."),
            within(&cells, "must", "is within", "5")
        );
        assert_eq!(
            t("Cell B9 should be within 0.01 of cell C4."),
            within(&cells, "should", "is within", "0.01")
        );
        // A percent, by its sign or its word, is the percent itself.
        assert_eq!(
            t("Cell B9 should be within 5% of cell C4."),
            within(&cells, "should", "is within percent of", "5")
        );
        assert_eq!(
            t("Cell B9 must be within 2.5 percent of cell C4."),
            within(&cells, "must", "is within percent of", "2.5")
        );
        // The difference allowed is any value, and so are the two sides.
        assert_eq!(
            t("Cell B9 must be within cell D1 of cell C4."),
            within(&cells, "must", "is within", "(range \"d1\")")
        );
        assert_eq!(
            t("Cell B9 must be within cell D1 percent of cell C4."),
            within(&cells, "must", "is within percent of", "(range \"d1\")")
        );
        assert_eq!(
            t("Total should be within 5% of last-total."),
            within(
                &of_values("total", "last-total"),
                "should",
                "is within percent of",
                "5"
            )
        );
        assert_eq!(
            t("Summary!B9 must be within 100 of sum of range GL!C2:C40."),
            within(
                &of_values("(range \"summary!b9\")", "(sum-of (range \"gl!c2:c40\"))"),
                "must",
                "is within",
                "100"
            )
        );
        // A percent that is not said last is a number like any other.
        assert_eq!(
            t("Cell B9 must be within 50% times 10 of cell C4."),
            within(&cells, "must", "is within", "(* (/ 50 100) 10)")
        );
        // The form of a whole percent, and of what is none.
        assert_eq!(whole_percent("(/ 5 100)"), Some("5"));
        assert_eq!(
            whole_percent("(/ (range \"d1\") 100)"),
            Some("(range \"d1\")")
        );
        assert_eq!(whole_percent("(/ (/ 5 100) 100)"), Some("(/ 5 100)"));
        assert_eq!(whole_percent("(+ 2 (/ 5 100))"), None);
        assert_eq!(whole_percent("(/ 10 (/ 100 100))"), None);
        assert_eq!(whole_percent("(/ 5 100) 100)"), None);
        assert_eq!(whole_percent("5"), None);
        for (form, one) in [
            ("5", true),
            ("-2.5", true),
            ("last-total", true),
            ("(range \"d1\")", true),
            ("\"a b\"", true),
            ("\"a \\\" b\"", true),
            ("(f \"a ) b\" (g 1))", true),
            ("", false),
            ("5 6", false),
            ("(a) (b)", false),
            ("(a))", false),
            ("\"a\" b", false),
            ("(a", false),
        ] {
            assert_eq!(is_one_form(form), one, "{form}");
        }
    }

    #[test]
    fn what_a_control_cannot_say_is_refused_by_name() {
        let g = english();
        let id = |s: &str| g.translate_sentence(s).expect_err(s).id;
        // An act whose arm has not shipped.
        assert_eq!(id("Show cell A1?"), "english-act-question");
        assert_eq!(id("Should cell A1 be empty?"), "english-act-question");
        assert_eq!(id("About sheet Invoices:"), "english-act-topic");
        // The two words are never names.
        assert_eq!(id("Set must to 5."), "english-control-shape");
        assert_eq!(id("Log should."), "english-control-shape");
        assert_eq!(id("Create a number called must."), "english-control-shape");
        // What stands where a control's parts should.
        assert_eq!(id("Must cell B9 equal 5."), "english-control-shape");
        assert_eq!(
            id("Count of range A1:A9 must be 5."),
            "english-control-shape"
        );
        assert_eq!(id("Cell B9 must."), "english-control-shape");
        assert_eq!(id("Cell B9 must equal."), "english-control-shape");
        assert_eq!(id("Cell B9 must equal 5 6."), "english-control-shape");
        assert_eq!(id("Column G must be empty."), "english-control-shape");
        // Withheld by name.
        assert_eq!(
            id("If cell B9 is 5, cell C4 must be 6."),
            "english-control-not-alone"
        );
        assert_eq!(
            id("Cell B9 must equal 5 and cell C4 must equal 6."),
            "english-control-joined"
        );
        assert_eq!(id("Cell B9 must equal 5 or 6."), "english-control-joined");
        assert_eq!(
            id("Cell B9 and cell C4 must be empty."),
            "english-control-joined"
        );
        assert_eq!(
            id("No cell in column G should contain \"x\"."),
            "english-control-quantified"
        );
        assert_eq!(
            id("Every row of Table Bank should match a row of Table Ledger."),
            "english-control-quantified"
        );
        assert_eq!(
            id("At most 3 invoices should be overdue."),
            "english-control-quantified"
        );
        // A difference allowed is said one way (`a_control_allows_a_difference`):
        // "within" out of its place, and a word that allows a difference
        // and names no number, are refused by name.
        for s in [
            "Cell B9 must equal cell C4 within 5.",
            "Cell B9 must within 5 of cell C4.",
            "Cell B9 should roughly equal cell C4.",
            "Cell B9 should be roughly cell C4.",
            "Cell B9 must be about 100.",
            "Cell B9 must equal approximately 100.",
            "Cell B9 should be at least around 100.",
        ] {
            assert_eq!(id(s), "english-control-tolerance", "{s}");
        }
        assert_eq!(
            id("Cell B9 must not be within 5 of cell C4."),
            "english-control-negation"
        );
        for s in [
            "Cell B9 must be within of cell C4.",
            "Cell B9 must be within 5 cell C4.",
            "Cell B9 must be within 5 of.",
            "Cell B9 must be within 2 plus 5% of cell C4.",
            "Cell B9 must be within 5 of cell C4 exactly.",
        ] {
            assert_eq!(id(s), "english-control-shape", "{s}");
        }
        assert_eq!(
            id("Cell B9 of sheet Summary must equal 5."),
            "english-control-of-sheet"
        );
        assert_eq!(
            id("Cell B9 must equal cell C4 of sheet GL."),
            "english-control-of-sheet"
        );
        assert_eq!(
            id("'Q1 Data'!B9 must equal GL!C4."),
            "english-control-quoted-sheet"
        );
        assert_eq!(
            id("Cell B9 must equal 'Q1 Data'!C4."),
            "english-control-quoted-sheet"
        );
        assert_eq!(
            id("Cell B9 must not be greater than 5."),
            "english-control-negation"
        );
        assert_eq!(
            id("Cell B9 must not start with \"x\"."),
            "english-control-negation"
        );
        // A refusal's words, whole, once.
        let e = g
            .translate_sentence("Cell B9 should roughly equal cell C4.")
            .unwrap_err();
        assert_eq!(
            e.text,
            "'cell b9 should roughly equal cell c4.' says 'roughly', and a control allows a difference only as a number, said this way: 'Cell B9 must be within 5 of cell C4.' or 'Cell B9 must be within 5% of cell C4.' (line 1)"
        );
        let e = g
            .translate_sentence("Cell B9 must be within of cell C4.")
            .unwrap_err();
        assert_eq!(
            e.text,
            "'cell b9 must be within of cell c4.' says 'must', so it is a control, and in it I expected the difference allowed after 'within', a number or a percent but found 'of'. A control reads like 'Cell B9 must equal cell C4.', 'Cell D2 must not be empty.' or 'Column G should not contain \"Unpaid\".' The words must and should are never names. (line 1)"
        );
        let e = g
            .translate_sentence("Cell B9 must be within 2 plus 5% of cell C4.")
            .unwrap_err();
        assert_eq!(
            e.text,
            "'cell b9 must be within 2 plus 5 % of cell c4.' says 'must', so it is a control, and in it I expected a percent that is the whole of the difference allowed, as in 'within 5% of' but found '2 plus 5 %'. A control reads like 'Cell B9 must equal cell C4.', 'Cell D2 must not be empty.' or 'Column G should not contain \"Unpaid\".' The words must and should are never names. (line 1)"
        );
        let e = g.translate_sentence("Set must to 5.").unwrap_err();
        assert_eq!(
            e.text,
            "'set must to 5.' says 'must', so it is a control, and in it I expected a comparison after 'must' but found 'to'. A control reads like 'Cell B9 must equal cell C4.', 'Cell D2 must not be empty.' or 'Column G should not contain \"Unpaid\".' The words must and should are never names. (line 1)"
        );
        let e = g.translate_sentence("Is cell A1 empty?").unwrap_err();
        assert_eq!(
            e.text,
            "'is cell a1 empty?' ends with a question mark, and Frazaro does not answer questions yet. To have something done, end the sentence with a period: 'Show cell A1.' To say what must be true, write a control: 'Cell A1 must not be empty.' (line 1)"
        );
    }

    #[test]
    fn a_control_stands_at_the_top_of_a_program() {
        let g = english();
        let vla = g
            .translate_program(
                "Go to sheet Summary.\nCell B9 must equal cell C4.\nCell D2 should not be empty.\n",
            )
            .unwrap_or_else(|e| panic!("{}", e.text))
            .vla;
        // The two names are declared once, each control is handed its line.
        assert_eq!(vla.matches("(dim vla-control-left)").count(), 1, "{vla}");
        assert_eq!(vla.matches("(dim vla-control-right)").count(), 1, "{vla}");
        assert!(vla.contains("(vlacontrol 2 \"must\" \"equals\" (= (vlacompare vla-control-left vla-control-right) 0) vla-control-left vla-control-right)"), "{vla}");
        assert!(vla.contains("(vlacontrol 3 \"should\" \"is not empty\" (not (blank? vla-control-left)) vla-control-left vla-control-right)"), "{vla}");
        // Each is compared only where its two values can be, and recorded
        // as not checked otherwise, under its own line.
        assert_eq!(
            vla.matches(
                "(if (vlacomparable vla-control-left vla-control-right) (then (vlacontrol "
            )
            .count(),
            2,
            "{vla}"
        );
        assert!(vla.contains("(else (vlacontrolunchecked 2 \"must\" \"equals\" vla-control-left vla-control-right))"), "{vla}");
        assert!(vla.contains("(else (vlacontrolunchecked 3 \"should\" \"is not empty\" vla-control-left vla-control-right))"), "{vla}");
        // The name a difference allowed is read into is declared only where
        // a control allows one (AXM.14, slice 2), and then once.
        assert_eq!(vla.matches("vla-control-allowed").count(), 0, "{vla}");
        let vla = g
            .translate_program(
                "Cell B9 must be within 5 of cell C4.\nCell B9 should be within cell D1 percent of cell C4.\nCell B9 must equal cell C4.\n",
            )
            .unwrap_or_else(|e| panic!("{}", e.text))
            .vla;
        for name in ["left", "right", "allowed"] {
            let dim = format!("(dim vla-control-{name})");
            assert_eq!(vla.matches(&dim).count(), 1, "{dim}: {vla}");
        }
        assert!(vla.contains("(set! vla-control-allowed 5) (vlacontrolwithin 1 \"must\" \"is within\" vla-control-left vla-control-right vla-control-allowed)"), "{vla}");
        assert!(vla.contains("(set! vla-control-allowed (range \"d1\")) (vlacontrolwithin 2 \"should\" \"is within percent of\" vla-control-left vla-control-right vla-control-allowed)"), "{vla}");
        assert!(vla.contains("(vlacontrol 3 \"must\" \"equals\""), "{vla}");
        // Nowhere else: a block, an action, a handler.
        let id = |text: &str| g.translate_program(text).expect_err(text).id;
        assert_eq!(
            id("If cell A1 is 5:\nCell B9 must equal 5.\nDone.\n"),
            "english-control-not-alone"
        );
        assert_eq!(
            id("To check:\nCell B9 must equal 5.\n\nCheck.\n"),
            "english-control-not-alone"
        );
        assert_eq!(
            id("Repeat 3 times:\nCell B9 should be 5.\nDone.\n"),
            "english-control-not-alone"
        );
        // The first words that are the program's own make no exception.
        assert_eq!(id("To must:\nLog 1.\n"), "english-control-shape");
        assert_eq!(id("Define must as 5.\n"), "english-control-shape");
        assert_eq!(
            id("Define limit as 5.\nShow limit?\n"),
            "english-act-question"
        );
        // A raw form's words are its own, and the row under it is read alone.
        let vla = g
            .translate_program("(debug-print \"must\")\nCell B9 must equal 5.\n")
            .unwrap_or_else(|e| panic!("{}", e.text))
            .vla;
        assert!(
            vla.contains("(debug-print \"must\")") && vla.contains("(vlacontrol 2 "),
            "{vla}"
        );
    }

    /// AXM.2's fourth ruling: a cell said with its sheet as Excel says it is
    /// that cell where a value is read, as it was where a place is named.
    #[test]
    fn a_cell_on_another_sheet_is_a_value() {
        let g = english();
        let t = |s: &str| {
            g.translate_sentence(s)
                .unwrap_or_else(|e| panic!("{s}: {}", e.text))
        };
        assert_eq!(
            t("Put Summary!B9 into cell A1."),
            "(set! (range \"a1\") (range \"summary!b9\"))"
        );
        assert_eq!(
            t("If Summary!B9 equals GL!C4, log 1."),
            "(if (= (vlacompare (range \"summary!b9\") (range \"gl!c4\")) 0) (then (debug-print 1)))"
        );
        assert_eq!(
            t("Put 5 into Summary!B9."),
            "(set! (range \"summary!b9\") 5)"
        );
        // A word with a bang and no cell after it stays the word it was.
        assert_eq!(t("Log data!rate."), "(debug-print data!rate)");
    }
}
