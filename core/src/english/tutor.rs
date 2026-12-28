//! The second reading (LE.12, its first slice): a sentence the grammar has
//! refused, read again by what each of its words can be, and answered with
//! the sentences that work, written in the person's own words. The port's
//! own for now; the reference follows it, held to what this module writes.
//!
//! The matcher reads a sentence from its left edge, a rule at a time, and
//! refuses what it cannot prove. That is the wall, and nothing here moves
//! it: a second reading is made only of a sentence already refused, it
//! accepts nothing, and every sentence it offers is one the grammar itself
//! was asked and read (`readings::reading`, a sentence alone, as a proof's
//! is read). So no spelling is granted and no meaning moves (SD-4), and the
//! reading finds no meaning of its own: it names loaded rules, as the
//! refusal has since LE.2, and the grammar says what each sentence is.
//!
//! The order of work is Constraint Grammar's (Karlsson 1990), taken for the
//! one moment it suits:
//!
//! - *Every word keeps what it can be.* The sentence is cut into its words
//!   as the tokenizer cuts it, each with what the person wrote, a dropped
//!   word (`the`) travelling with the word after it. A word is a number, a
//!   text in quotes, a cell or a range by its shape, a color, a name by its
//!   spelling (a digit or a mark in it, or a capital where no sentence
//!   begins), a word the phrasebook holds, or a word it does not. Nothing
//!   is authored: the dictionary is the rule store read by word
//!   (`Rule::sigs`), with the words a value is said with, the function
//!   words and the function phrases.
//! - *A reading is settled by what stands beside the word, and not gone
//!   back on.* A rule's word before a word shaped like the place the rule
//!   writes after it, `cell` before `B2`, is that place's word: the two stay
//!   side by side and the word is no name. A number, a text, a place by its
//!   shape, a color and a name are the person's: they are moved with their
//!   phrase and never taken out or read as another word. Only a plain word
//!   is. And a word no rule holds, which the grammar reads as a rule's own
//!   word a letter or two away, is that word misspelled: no reading that
//!   keeps it as written stands beside that one.
//! - *Every loaded rule is a candidate until the words cannot fill it.* A
//!   sentence is asked of the grammar only when some shape of some rule can
//!   be filled by its words in their order ([`fits`]).
//! - *One repair an offer*, of six: the sentence's end, where it has none; a
//!   phrase moved, the same words in another order; a word taken out; a
//!   word added, a fixed word of a rule or a word a value is said with
//!   (`sum of`), which no rule's shape writes; a word read as a fixed word
//!   of a rule within two changes of a letter, two letters changing places
//!   counted as one; and words written side by side read as one text, in
//!   quotes.
//! - *The most that is known, and no more.* The sentences the grammar reads
//!   are gathered by what they come to. One form: its sentence, the earlier
//!   rule's. Two or three: every one, and none alone. More, or none: no
//!   sentence, and the refusal stands as it does.
//!
//! A word a rule supplies, added or read in a misspelled word's place, is
//! offered only where the grammar reads the sentence by a rule that supplied
//! it. And the work is bounded: a sentence longer than [`LONGEST`] words is
//! left alone, and past [`BUDGET`] sentences asked no offer is made at all.
//!
//! What this slice leaves: the words of a lesson, which are the message
//! catalogue's and no code's; the names a program has made, which a reading
//! inside a program would keep as values; and the refusal itself, which
//! says nothing of this until the reference does (SD-18).

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};

use super::grammar::Grammar;
use super::matcher::{is_num_tok, is_str_tok, is_word_tok, ref_shape_ok, Parser};
use super::readings::{reading_by, Side};
use super::tokenize::tokenize;
use super::words::is_color_word;

/// The sentences one second reading may ask of the grammar. Past it no
/// offer is made, and the refusal stands as it does.
pub const BUDGET: usize = 64;

/// The longest sentence read a second time, in words as the grammar counts
/// them.
pub const LONGEST: usize = 32;

/// The most sentences offered, each of a form of its own.
pub const MOST: usize = 3;

/// How far a misspelled word may stand from the fixed word it is read as:
/// changes of a letter, two letters changing places counted as one.
pub const REACH: usize = 2;

/// The word the engine reads a function word with (`sum of`), which is the
/// value grammar's own and no rule's.
const OF: &str = "of";

/// The one thing changed between the sentence refused and a sentence
/// offered.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum Repair {
    /// The sentence had no end, and has one.
    Ended,
    /// A phrase stands elsewhere: `phrase` stood before `past`, and stands
    /// after it. Both are the person's words.
    Moved { phrase: String, past: String },
    /// A word was missing, and is added: a fixed word of the rule, or a word
    /// a value is said with.
    Added { word: String },
    /// A word that is no part of the sentence, taken out.
    Removed { word: String },
    /// A word read as a fixed word of the rule: what was written, and what
    /// it was read as.
    Respelled { wrote: String, read: String },
    /// Words written side by side, read as one text and put in quotes.
    Joined { words: String },
}

/// A sentence that works, offered for a sentence refused.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Offer {
    /// The sentence, in the person's own words.
    pub sentence: String,
    pub repair: Repair,
    /// The pattern of the rule that reads it, or none where a form of the
    /// engine's own does.
    pub rule: Option<String>,
    /// What the grammar writes for it, white space normalized: its form.
    pub wrote: String,
}

/// What a word of the refused sentence was read as.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Reading {
    Number,
    /// A text in quotes.
    Text,
    /// A cell, by its shape.
    Cell,
    /// A range, by its shape.
    Range,
    Color,
    /// A name, by its spelling: a digit or a mark in it, or a capital where
    /// no sentence begins.
    Name,
    /// A word the phrasebook holds: a fixed word of some loaded rule, or a
    /// word a value is said with.
    Held,
    /// A word the phrasebook does not hold: a name, or a word it lacks.
    Unheld,
    /// Several tokens the person wrote as one word, kept whole.
    Whole,
}

impl Reading {
    /// Whether a word read so may be taken out, or read as another word. A
    /// place, a value, a text and a name never are.
    pub fn plain(self) -> bool {
        matches!(self, Reading::Held | Reading::Unheld)
    }
}

/// A word of the refused sentence, as written, and what it was read as.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Word {
    pub text: String,
    pub reading: Reading,
}

/// What a second reading found.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Lesson {
    /// No sentence, one, or two or three of different forms.
    pub offers: Vec<Offer>,
    /// The sentence's words, each with what it was read as.
    pub words: Vec<Word>,
    /// Whether the sentence had its end.
    pub ended: bool,
    /// The sentences asked of the grammar.
    pub asked: usize,
    /// The forms left where there were more than [`MOST`], and so no offer.
    pub left: usize,
    /// The budget ran out, and so no offer is made.
    pub spent: bool,
}

/// One piece of a rule's shape.
#[derive(Clone, Debug, PartialEq, Eq)]
enum Piece {
    /// A fixed word.
    Word(String),
    /// A slot, by its category.
    Slot(String),
}

/// One shape a rule can present (`Rule::sigs`), and the rule, by its place
/// in the store.
#[derive(Clone, Debug)]
struct Shape {
    rule: usize,
    pieces: Vec<Piece>,
}

/// A word of the sentence, or a word a rule supplies, as it is written into
/// a sentence offered.
#[derive(Clone, Debug)]
struct Item {
    /// The tokens the engine makes of it: one, almost always.
    toks: Vec<String>,
    /// What is written: the dropped words before it, then the word.
    written: Vec<String>,
    /// A comma was written after it.
    comma: bool,
    /// It began the refused sentence.
    head: bool,
    /// Its first written word loses its capital where it no longer begins
    /// the sentence: a dropped word, or a word a rule holds.
    lowers: bool,
    reading: Reading,
    /// Where it stood in the refused sentence.
    at: usize,
    /// A fixed word before the place it names, `cell` before a word shaped
    /// like a cell: the two stay side by side, and the word is no name.
    bound: bool,
    /// A word a rule supplied: it stands for the rule's fixed word, and
    /// fills no slot.
    supplied: bool,
    /// A word a value can begin with, a function word or the first word of
    /// a function phrase: it may begin a slot though its rule holds it too.
    opens: bool,
}

impl Item {
    /// The word as the person wrote it, the dropped words before it left out.
    fn text(&self) -> &str {
        self.written.last().map_or("", String::as_str)
    }

    /// The token a shape is filled by: the word's own, or nothing where it
    /// is several, which fills no fixed word and no slot of one word.
    fn tok(&self) -> &str {
        match self.toks.as_slice() {
            [one] => one,
            _ => "",
        }
    }

    fn supplied(word: &str) -> Item {
        Item {
            toks: vec![word.to_string()],
            written: vec![word.to_string()],
            comma: false,
            head: false,
            lowers: false,
            reading: Reading::Held,
            at: 0,
            bound: false,
            supplied: true,
            opens: false,
        }
    }

    /// A word a value is said with, added where the value lacks it: a word
    /// of the sentence like any other, which stands in a slot.
    fn valued(word: &str) -> Item {
        Item {
            supplied: false,
            opens: true,
            ..Item::supplied(word)
        }
    }
}

/// A word as a shape is filled by it.
#[derive(Clone, Copy, Debug)]
struct Tok<'a> {
    tok: &'a str,
    /// Its place: in the refused sentence where a phrase was moved, so that
    /// a slot of several words is filled only by words the person wrote side
    /// by side; in the sentence asked otherwise.
    at: usize,
    bound: bool,
    supplied: bool,
    /// A word some rule holds, written small: a rule fills no slot of its
    /// own with a word of its own.
    held: bool,
}

impl Tok<'_> {
    /// A word the matcher steps over before a fixed word (`skip_articles`).
    fn article(&self) -> bool {
        !self.supplied && article(self.tok)
    }
}

/// The refused sentence, cut as the tokenizer cuts it.
struct Said {
    items: Vec<Item>,
    /// Dropped words written after the last word.
    tail: Vec<String>,
    /// The end as written, where there is one.
    end: Option<char>,
    /// The text read, curly quotes straightened.
    text: String,
}

/// A sentence to ask, the repair that made it, the word of the person's it
/// changes, and the rules that offer it, those a shape of which its words
/// fill: none for a sentence given its end, which any rule may read.
struct Candidate {
    sentence: String,
    repair: Repair,
    word: Option<usize>,
    by: Vec<usize>,
}

/// A sentence the grammar read.
struct Found {
    sentence: String,
    repair: Repair,
    word: Option<usize>,
    rule: Option<String>,
    /// The reading rule's place in the store, a form of the engine's own
    /// before every rule.
    at: usize,
    wrote: String,
}

/// The asking: every sentence asked once, and no more than [`BUDGET`].
struct Asking<'a, 'g> {
    g: &'g Grammar,
    parser: &'a mut Parser<'g>,
    asked: HashMap<String, Side>,
    spent: bool,
}

impl Asking<'_, '_> {
    /// The candidates the grammar reads, each by a rule that offered it: a
    /// sentence the grammar reads by another rule is another sentence.
    fn read(&mut self, made: Vec<Candidate>) -> Vec<Found> {
        let mut found: Vec<Found> = Vec::new();
        for c in made {
            let side = match self.asked.get(&c.sentence) {
                Some(side) => side.clone(),
                None => {
                    if self.asked.len() == BUDGET {
                        self.spent = true;
                        break;
                    }
                    let side = reading_by(self.parser, self.g, &c.sentence);
                    self.asked.insert(c.sentence.clone(), side.clone());
                    side
                }
            };
            let Side::Read { rule, wrote } = side else {
                continue;
            };
            let at = match &rule {
                Some(text) => self.g.rules().iter().position(|r| r.text == *text),
                None => None,
            };
            if !c.by.is_empty() && !at.is_some_and(|at| c.by.contains(&at)) {
                continue;
            }
            found.push(Found {
                sentence: c.sentence,
                repair: c.repair,
                word: c.word,
                rule,
                at: at.map_or(0, |at| at + 1),
                wrote,
            });
        }
        found
    }
}

/// A grammar's rule store read by word: what a second reading reads from.
pub struct Tutor<'g> {
    g: &'g Grammar,
    /// The parser every sentence is asked of, kept as the proofs' runner
    /// keeps one.
    parser: RefCell<Parser<'g>>,
    shapes: Vec<Shape>,
    /// A fixed word to the shapes that begin with it.
    by_first: HashMap<String, Vec<usize>>,
    /// The shapes a slot begins, which any word may begin.
    slot_first: Vec<usize>,
    /// Every fixed word of every shape, and every word a value is said
    /// with: a function word, and a function phrase's words.
    held: HashSet<String>,
    /// A fixed word to the places some shape writes directly after it, a
    /// cell or a range: `cell` before a cell.
    keywords: HashMap<String, Vec<String>>,
    /// The fixed words some shape writes directly before a slot of one word.
    markers: HashSet<String>,
    /// Each rule's fixed words, by the rule's place in the store.
    rule_words: Vec<HashSet<String>>,
    /// The words a value can begin with: a function word, and the first
    /// word of a function phrase.
    value_first: HashSet<String>,
}

/// One sentence read a second time. Meant for a sentence the grammar
/// refused as no sentence of its own (`english-parse-error`); of any other
/// it says what it finds, and the caller decides whether that is asked.
pub fn second_reading(g: &Grammar, sentence: &str) -> Lesson {
    Tutor::new(g).second_reading(sentence)
}

impl<'g> Tutor<'g> {
    pub fn new(g: &'g Grammar) -> Tutor<'g> {
        let mut tutor = Tutor {
            g,
            parser: RefCell::new(Parser::new(g)),
            shapes: Vec::new(),
            by_first: HashMap::new(),
            slot_first: Vec::new(),
            held: HashSet::new(),
            keywords: HashMap::new(),
            markers: HashSet::new(),
            rule_words: vec![HashSet::new(); g.rules().len()],
            value_first: HashSet::new(),
        };
        for (rule, r) in g.rules().iter().enumerate() {
            for sig in &r.sigs {
                let pieces: Vec<Piece> = sig
                    .split('|')
                    .filter(|p| !p.is_empty())
                    .map(
                        |p| match p.strip_prefix('{').and_then(|q| q.strip_suffix('}')) {
                            Some(cat) => Piece::Slot(cat.to_string()),
                            None => Piece::Word(p.to_string()),
                        },
                    )
                    .collect();
                let at = tutor.shapes.len();
                match pieces.first() {
                    None => continue,
                    Some(Piece::Word(w)) => tutor.by_first.entry(w.clone()).or_default().push(at),
                    Some(Piece::Slot(_)) => tutor.slot_first.push(at),
                }
                for (i, p) in pieces.iter().enumerate() {
                    let Piece::Word(w) = p else {
                        continue;
                    };
                    tutor.held.insert(w.clone());
                    tutor.rule_words[rule].insert(w.clone());
                    let Some(Piece::Slot(cat)) = pieces.get(i + 1) else {
                        continue;
                    };
                    if one_word_slot(cat) {
                        tutor.markers.insert(w.clone());
                    }
                    if cat == "cell" || cat == "range" {
                        let places = tutor.keywords.entry(w.clone()).or_default();
                        if !places.contains(cat) {
                            places.push(cat.clone());
                        }
                    }
                }
                tutor.shapes.push(Shape { rule, pieces });
            }
        }
        // The words a value is said with are the phrasebook's too: a function
        // word (`sum`, read with `of`), and a function phrase's words.
        for shown in g.fn_display() {
            if let Some(word) = shown.split(' ').next() {
                tutor.held.insert(word.to_string());
                tutor.value_first.insert(word.to_string());
            }
        }
        for phrase in g.phrases() {
            tutor.held.extend(phrase.words.iter().cloned());
            tutor.value_first.extend(phrase.words.first().cloned());
            for item in &phrase.clause {
                if is_word_tok(item) {
                    tutor.held.insert(item.clone());
                }
            }
        }
        tutor
    }

    pub fn second_reading(&self, sentence: &str) -> Lesson {
        let mut lesson = Lesson::default();
        let Some(said) = self.said(sentence) else {
            return lesson;
        };
        lesson.ended = said.end.is_some();
        lesson.words = said
            .items
            .iter()
            .map(|it| Word {
                text: it.text().to_string(),
                reading: it.reading,
            })
            .collect();
        if said.items.is_empty() {
            return lesson;
        }
        let mut parser = self.parser.borrow_mut();
        let mut asking = Asking {
            g: self.g,
            parser: &mut parser,
            asked: HashMap::new(),
            spent: false,
        };
        let found: Vec<Found> = if said.end.is_none() {
            // A sentence with no end is given its end and nothing more: one
            // repair an offer.
            asking.read(self.ended(&said))
        } else if said.items.len() > LONGEST {
            Vec::new()
        } else {
            // A word no rule holds, which the grammar reads as a rule's own
            // word a letter or two away, is that word misspelled, and no
            // reading that keeps it as it was written stands beside that.
            let respelled = asking.read(self.respelled(&said));
            let misspelled: Vec<usize> = respelled
                .iter()
                .filter_map(|f| f.word)
                .filter(|&k| said.items[k].reading == Reading::Unheld)
                .collect();
            if misspelled.is_empty() {
                let mut found = asking.read(self.moved(&said));
                found.extend(asking.read(self.one_word(&said)));
                found.extend(asking.read(self.joined(&said)));
                found.extend(respelled);
                found
            } else {
                respelled
                    .into_iter()
                    .filter(|f| f.word.is_some_and(|k| misspelled.contains(&k)))
                    .collect()
            }
        };
        lesson.asked = asking.asked.len();
        if asking.spent {
            lesson.spent = true;
            return lesson;
        }
        // One answer a form, the earlier rule's; the forms in the order
        // their first sentence was made.
        let mut forms: Vec<Found> = Vec::new();
        for f in found {
            match forms.iter_mut().find(|k| k.wrote == f.wrote) {
                Some(kept) => {
                    if f.at < kept.at {
                        *kept = f;
                    }
                }
                None => forms.push(f),
            }
        }
        if forms.len() > MOST {
            lesson.left = forms.len();
        } else {
            lesson.offers = forms
                .into_iter()
                .map(|f| Offer {
                    sentence: f.sentence,
                    repair: f.repair,
                    rule: f.rule,
                    wrote: f.wrote,
                })
                .collect();
        }
        lesson
    }

    /// The sentence cut into its words, or nothing where it is no one plain
    /// sentence: a text the tokenizer refuses, a block's first line, a raw
    /// form, more than one sentence, or anything this cut and the
    /// tokenizer's do not make alike.
    fn said(&self, sentence: &str) -> Option<Said> {
        let text = sentence.replace(['\u{201C}', '\u{201D}'], "\"");
        let whole = tokenize(&text).ok()?;
        let mut parts = chunks(&text);
        let mut end = None;
        if let Some(last) = parts.last_mut() {
            if let Some(c) = last.chars().last() {
                if c == '.' || c == '!' || c == '?' {
                    last.pop();
                    end = Some(c);
                    if last.is_empty() {
                        parts.pop();
                    }
                }
            }
        }
        let mut items: Vec<Item> = Vec::new();
        let mut lead: Vec<String> = Vec::new();
        for mut part in parts {
            let mut comma = false;
            if part == "," {
                items.last_mut()?.comma = true;
                continue;
            }
            if part.len() > 1 && part.ends_with(',') {
                part.pop();
                comma = true;
            }
            let toks = tokenize(&part).ok()?.texts().to_vec();
            if toks.is_empty() {
                if comma {
                    return None;
                }
                lead.push(part);
                continue;
            }
            if toks
                .iter()
                .any(|t| matches!(t.as_str(), "." | "?" | ":" | "|" | ",") || t.starts_with('('))
            {
                return None;
            }
            let mut reading = self.reading_of(&toks);
            // A capital where no sentence begins is a name's.
            let begins = items.is_empty() && lead.is_empty();
            if reading.plain() && !begins && part.starts_with(|c: char| c.is_ascii_uppercase()) {
                reading = Reading::Name;
            }
            let mut written = std::mem::take(&mut lead);
            written.push(part);
            items.push(Item {
                toks,
                lowers: written.len() > 1 || reading == Reading::Held,
                written,
                comma,
                head: items.is_empty(),
                reading,
                at: items.len(),
                bound: false,
                supplied: false,
                opens: false,
            });
        }
        // The two cuts make the same tokens, or the sentence is not read.
        let mut flat: Vec<&str> = Vec::new();
        for it in &items {
            flat.extend(it.toks.iter().map(String::as_str));
            if it.comma {
                flat.push(",");
            }
        }
        match end {
            Some('?') => flat.push("?"),
            Some(_) => flat.push("."),
            None => {}
        }
        if flat != whole.texts().iter().map(String::as_str).collect::<Vec<_>>() {
            return None;
        }
        for it in &mut items {
            it.opens = self.value_first.contains(it.tok());
        }
        // A rule's word before the place it names is that place's word.
        for i in 1..items.len() {
            let place = &items[i];
            if !matches!(place.reading, Reading::Cell | Reading::Range) {
                continue;
            }
            let named = self
                .keywords
                .get(items[i - 1].tok())
                .is_some_and(|cats| cats.iter().any(|cat| ref_shape_ok(cat, place.tok())));
            items[i - 1].bound = named;
        }
        Some(Said {
            items,
            tail: lead,
            end,
            text,
        })
    }

    fn reading_of(&self, toks: &[String]) -> Reading {
        let [t] = toks else {
            return Reading::Whole;
        };
        if is_str_tok(t) {
            Reading::Text
        } else if is_num_tok(t) {
            Reading::Number
        } else if ref_shape_ok("cell", t) {
            Reading::Cell
        } else if ref_shape_ok("range", t) {
            Reading::Range
        } else if is_color_word(t) {
            Reading::Color
        } else if self.held.contains(t.as_str()) {
            Reading::Held
        } else if !is_word_tok(t) || t.bytes().any(|b| !b.is_ascii_lowercase()) {
            Reading::Name
        } else {
            Reading::Unheld
        }
    }

    /// The rules a shape of which passes, of the shapes that may read a
    /// sentence beginning with these words: those its first word begins, and
    /// those a slot begins.
    fn begun_by(&self, toks: &[Tok], mut pass: impl FnMut(&Shape) -> bool) -> Vec<usize> {
        let first = toks.iter().find(|t| !t.article()).map_or("", |t| t.tok);
        let begun = self.by_first.get(first).map_or(&[][..], Vec::as_slice);
        let mut rules: Vec<usize> = Vec::new();
        for &at in begun.iter().chain(&self.slot_first) {
            let shape = &self.shapes[at];
            if !rules.contains(&shape.rule) && pass(shape) {
                rules.push(shape.rule);
            }
        }
        rules
    }

    /// Whether the words can fill a shape, in their order, and by which
    /// piece each word is taken ([`fits`]).
    fn fits(&self, shape: &Shape, toks: &[Tok]) -> Option<Vec<usize>> {
        fits(&shape.pieces, toks, &self.rule_words[shape.rule])
    }

    /// The sentence's end, where it has none.
    fn ended(&self, said: &Said) -> Vec<Candidate> {
        vec![Candidate {
            sentence: format!("{}.", said.text.trim_end()),
            repair: Repair::Ended,
            word: None,
            by: Vec::new(),
        }]
    }

    /// A phrase moved. Two runs of words that stand side by side change
    /// places, which is every way one run can move; a comma at the end of
    /// either is let go. A word and the place it names are not parted, and
    /// a run of nothing but articles is no phrase.
    fn moved(&self, said: &Said) -> Vec<Candidate> {
        let base = &said.items;
        let n = base.len();
        let parts = |p: usize| p > 0 && p < n && base[p - 1].bound;
        let idle = |run: &[Item]| run.iter().all(|it| article(it.tok()));
        let mut out: Vec<Candidate> = Vec::new();
        // A move changes no word, so the shapes that can be filled are those
        // whose every fixed word the sentence holds, whatever the order.
        let toks = view(base, true);
        let able: Vec<&Shape> = self
            .shapes
            .iter()
            .filter(|s| s.pieces.len() <= n && others_stand(s, usize::MAX, &toks))
            .collect();
        if able.is_empty() {
            return out;
        }
        let mut order: Vec<Tok> = Vec::with_capacity(n);
        for a in 0..n {
            if parts(a) {
                continue;
            }
            for b in a + 1..n {
                if parts(b) || idle(&base[a..b]) {
                    continue;
                }
                for c in b + 1..=n {
                    if parts(c) || idle(&base[b..c]) {
                        continue;
                    }
                    order.clear();
                    order.extend_from_slice(&toks[..a]);
                    order.extend_from_slice(&toks[b..c]);
                    order.extend_from_slice(&toks[a..b]);
                    order.extend_from_slice(&toks[c..]);
                    let mut by: Vec<usize> = Vec::new();
                    for shape in &able {
                        if !by.contains(&shape.rule) && self.fits(shape, &order).is_some() {
                            by.push(shape.rule);
                        }
                    }
                    if by.is_empty() {
                        continue;
                    }
                    let mut items: Vec<Item> = Vec::with_capacity(n);
                    items.extend_from_slice(&base[..a]);
                    items.extend_from_slice(&base[b..c]);
                    items.extend_from_slice(&base[a..b]);
                    items.extend_from_slice(&base[c..]);
                    items[a + (c - b) - 1].comma = false;
                    items[c - 1].comma = false;
                    out.push(Candidate {
                        sentence: written(&items, said),
                        repair: Repair::Moved {
                            phrase: phrase(&base[a..b]),
                            past: phrase(&base[b..c]),
                        },
                        word: None,
                        by,
                    });
                }
            }
        }
        out
    }

    /// One word too many, taken out; or one word missing, added: a fixed
    /// word of a rule, where the rule's shape is then filled, or a word a
    /// value is said with, where the value stands without it.
    fn one_word(&self, said: &Said) -> Vec<Candidate> {
        let base = &said.items;
        let n = base.len();
        let mut out: Vec<Candidate> = Vec::new();
        for k in 0..n {
            if !base[k].reading.plain() || base[k].bound || article(base[k].tok()) {
                continue;
            }
            // Its comma goes with it.
            let mut items = base.clone();
            let gone = items.remove(k);
            let left = view(&items, false);
            let by = self.begun_by(&left, |s| self.fits(s, &left).is_some());
            if by.is_empty() {
                continue;
            }
            out.push(Candidate {
                sentence: written(&items, said),
                repair: Repair::Removed {
                    word: gone.text().to_string(),
                },
                word: Some(k),
                by,
            });
        }
        let toks = view(base, false);
        // The word that begins the sentence, where it begins a sentence of
        // some rule, is the person's verb: no word is added before it, which
        // would make a value or a name of it.
        let verb = toks
            .iter()
            .position(|t| !t.article())
            .filter(|&at| self.by_first.contains_key(toks[at].tok));
        for shape in &self.shapes {
            if shape.pieces.len() > n + 1 {
                continue;
            }
            for (q, piece) in shape.pieces.iter().enumerate() {
                let Piece::Word(word) = piece else {
                    continue;
                };
                if !others_stand(shape, q, &toks) {
                    continue;
                }
                for k in 0..=n {
                    // And no word is added beside itself.
                    if verb.is_some_and(|at| k <= at)
                        || (k > 0 && toks[k - 1].tok == word)
                        || (k < n && toks[k].tok == word)
                    {
                        continue;
                    }
                    let mut with = toks.clone();
                    with.insert(
                        k,
                        Tok {
                            tok: word,
                            at: 0,
                            bound: false,
                            supplied: true,
                            held: true,
                        },
                    );
                    for (i, t) in with.iter_mut().enumerate() {
                        t.at = i;
                    }
                    if self.fits(shape, &with).is_none() {
                        continue;
                    }
                    let mut items = base.clone();
                    items.insert(k, Item::supplied(word));
                    propose(
                        &mut out,
                        written(&items, said),
                        Repair::Added { word: word.clone() },
                        None,
                        shape.rule,
                    );
                }
            }
        }
        // A value's own words, which no rule's shape writes: the word a
        // function word is read with, and each word of a function phrase
        // where the others stand side by side.
        let mut lacking: Vec<(usize, &str)> = Vec::new();
        for k in 0..n.saturating_sub(1) {
            if self.g.fn_of_target(base[k].tok()).is_some() && base[k + 1].tok() != OF {
                lacking.push((k + 1, OF));
            }
        }
        for phrase in self.g.phrases() {
            let words = &phrase.words;
            let m = words.len();
            if m < 2 || m - 1 > n {
                continue;
            }
            for j in 0..m {
                for k in 0..=n - (m - 1) {
                    let others = (0..m).filter(|&p| p != j);
                    if others.zip(k..).all(|(p, at)| base[at].tok() == words[p]) {
                        lacking.push((k + j, words[j].as_str()));
                    }
                }
            }
        }
        for (k, word) in lacking {
            if (k > 0 && base[k - 1].tok() == word) || (k < n && base[k].tok() == word) {
                continue;
            }
            // Before a number the word is the number's label, as a person
            // says "the value 5": nothing is applied to the number.
            if k < n && base[k].reading == Reading::Number {
                continue;
            }
            let mut items = base.clone();
            items.insert(k, Item::valued(word));
            let with = view(&items, false);
            let by = self.begun_by(&with, |s| self.fits(s, &with).is_some());
            let sentence = written(&items, said);
            if by.is_empty() || out.iter().any(|c| c.sentence == sentence) {
                continue;
            }
            out.push(Candidate {
                sentence,
                repair: Repair::Added {
                    word: word.to_string(),
                },
                word: None,
                by,
            });
        }
        out
    }

    /// A plain word read as a fixed word of a rule, within [`REACH`], where
    /// the rule's shape is then filled.
    fn respelled(&self, said: &Said) -> Vec<Candidate> {
        let base = &said.items;
        let toks = view(base, false);
        let mut out: Vec<Candidate> = Vec::new();
        for shape in &self.shapes {
            if shape.pieces.len() > base.len() {
                continue;
            }
            for (q, piece) in shape.pieces.iter().enumerate() {
                let Piece::Word(word) = piece else {
                    continue;
                };
                if !others_stand(shape, q, &toks) {
                    continue;
                }
                for (k, it) in base.iter().enumerate() {
                    if !it.reading.plain() || it.bound || article(it.tok()) {
                        continue;
                    }
                    if it.tok() == word || !near(it.tok(), word) {
                        continue;
                    }
                    let mut with = toks.clone();
                    with[k].tok = word;
                    with[k].supplied = true;
                    if self.fits(shape, &with).is_none() {
                        continue;
                    }
                    let mut items = base.clone();
                    let mut read = Item::supplied(word);
                    read.written = it.written.clone();
                    let last = read.written.len() - 1;
                    read.written[last] = word.clone();
                    read.comma = it.comma;
                    read.head = it.head;
                    items[k] = read;
                    propose(
                        &mut out,
                        written(&items, said),
                        Repair::Respelled {
                            wrote: it.text().to_string(),
                            read: word.clone(),
                        },
                        Some(k),
                        shape.rule,
                    );
                }
            }
        }
        out
    }

    /// Two or three words written side by side, read as one text: a name of
    /// more than one word, or a text written without its quotes. Only where
    /// a rule's shape takes the text in a slot a text of several words can
    /// fill: a sheet or a text; or a value, where the text is the whole of
    /// it and no word of it is the phrasebook's, a value being read by a
    /// grammar of its own, whose words, numbers and places are no text's.
    /// The text holds a word that is no rule's, no word of the rule that
    /// takes it, no span of cells, and no dropped word after its first; and
    /// a word that names what comes after it (`sheet`) begins no such text.
    /// A word written with a capital is a name's throughout.
    fn joined(&self, said: &Said) -> Vec<Candidate> {
        let base = &said.items;
        let n = base.len();
        let mut out: Vec<Candidate> = Vec::new();
        for i in 0..n {
            for j in i + 2..=(i + 3).min(n) {
                let run = &base[i..j];
                let whole = run.iter().all(|it| {
                    it.toks.len() == 1
                        && !matches!(it.reading, Reading::Text | Reading::Range)
                        && !it.bound
                });
                let parted = run[..run.len() - 1].iter().any(|it| it.comma)
                    || run[1..].iter().any(|it| it.written.len() > 1);
                let named = run.iter().any(|it| it.reading != Reading::Held);
                let marked = run[0].reading == Reading::Held && self.markers.contains(run[0].tok());
                if !whole || parted || !named || marked {
                    continue;
                }
                // The dropped words before the first word stay outside the
                // quotes; those inside the run are the person's, and stay.
                let mut words: Vec<&str> = vec![run[0].text()];
                for it in &run[1..] {
                    words.extend(it.written.iter().map(String::as_str));
                }
                let text = words.join(" ");
                let mut one = run[0].clone();
                let last = one.written.len() - 1;
                one.written[last] = format!("\"{text}\"");
                one.toks = vec![format!("\"{text}")];
                one.reading = Reading::Text;
                one.comma = run[run.len() - 1].comma;
                one.lowers = one.written.len() > 1;
                one.opens = false;
                let mut items: Vec<Item> = Vec::with_capacity(n);
                items.extend_from_slice(&base[..i]);
                items.push(one);
                items.extend_from_slice(&base[j..]);
                let toks = view(&items, false);
                let plain = run
                    .iter()
                    .all(|it| matches!(it.reading, Reading::Unheld | Reading::Name));
                let by = self.begun_by(&toks, |s| {
                    let Some(took) = self.fits(s, &toks) else {
                        return false;
                    };
                    let Some(Piece::Slot(cat)) = s.pieces.get(took[i]) else {
                        return false;
                    };
                    let own = &self.rule_words[s.rule];
                    if run
                        .iter()
                        .any(|it| it.reading == Reading::Held && own.contains(it.tok()))
                    {
                        return false;
                    }
                    match cat.as_str() {
                        "sheet" | "text" => true,
                        "expr" | "value" => {
                            let alone = (i == 0 || took[i - 1] != took[i])
                                && took.get(i + 1) != Some(&took[i]);
                            plain && alone
                        }
                        _ => false,
                    }
                });
                if by.is_empty() {
                    continue;
                }
                out.push(Candidate {
                    sentence: written(&items, said),
                    repair: Repair::Joined { words: text },
                    word: None,
                    by,
                });
            }
        }
        out
    }
}

/// The words as a shape is filled by them: each at its place in the refused
/// sentence where a phrase was moved, and at its place in the sentence asked
/// otherwise.
fn view(items: &[Item], moved: bool) -> Vec<Tok<'_>> {
    items
        .iter()
        .enumerate()
        .map(|(i, it)| Tok {
            tok: it.tok(),
            at: if moved { it.at } else { i },
            bound: it.bound,
            supplied: it.supplied,
            held: it.reading == Reading::Held && !it.opens,
        })
        .collect()
}

/// Whether every fixed word of a shape but the one at `q` stands among the
/// sentence's words: the cheap half of [`fits`], asked first.
fn others_stand(shape: &Shape, q: usize, toks: &[Tok]) -> bool {
    shape.pieces.iter().enumerate().all(|(i, p)| match p {
        Piece::Word(w) => i == q || toks.iter().any(|t| t.tok == w),
        Piece::Slot(_) => true,
    })
}

/// A candidate a rule supplied a word for, kept once by its sentence, the
/// rules that made it gathered.
fn propose(
    out: &mut Vec<Candidate>,
    sentence: String,
    repair: Repair,
    word: Option<usize>,
    rule: usize,
) {
    match out.iter_mut().find(|c| c.sentence == sentence) {
        Some(kept) => {
            if !kept.by.contains(&rule) {
                kept.by.push(rule);
            }
        }
        None => out.push(Candidate {
            sentence,
            repair,
            word,
            by: vec![rule],
        }),
    }
}

/// The words the matcher steps over before a fixed word (`skip_articles`).
fn article(tok: &str) -> bool {
    tok == "a" || tok == "an"
}

/// Whether a slot takes one word and no more.
fn one_word_slot(cat: &str) -> bool {
    matches!(
        cat,
        "name"
            | "var"
            | "text"
            | "range"
            | "cell"
            | "column"
            | "sheet"
            | "color"
            | "path"
            | "role"
            | "relation"
    )
}

/// Whether a word has the shape a slot of one word asks for: what the
/// matcher asks of it (`match_ref_token`), and no more.
fn fills(cat: &str, tok: &str) -> bool {
    if tok.is_empty() {
        return false;
    }
    // A span of cells is a range wherever it stands, and no name.
    if cat != "range" && ref_shape_ok("range", tok) && !ref_shape_ok("cell", tok) {
        return false;
    }
    match cat {
        "name" | "var" | "role" | "relation" => is_word_tok(tok),
        "sheet" => is_str_tok(tok) || tok != "this",
        "cell" | "range" | "column" | "color" => is_str_tok(tok) || ref_shape_ok(cat, tok),
        "path" => is_str_tok(tok) || is_word_tok(tok),
        _ => true,
    }
}

/// Whether the words can fill a shape, in their order, and by which piece
/// each word is taken (an article stepped over, by none). Each fixed word
/// stands where the shape writes it; a slot of one word is given a word of
/// its shape, and never a word that names the place after it or one a rule
/// supplied; every other slot takes one word or more, words that stand side
/// by side, and does not end on a word that names the place after it. And
/// no slot begins with a word its own rule holds (`own`), written small and
/// naming no place: a rule's `in` is its `in`, and no value. It proves
/// nothing: the grammar is asked of whatever passes.
fn fits(pieces: &[Piece], toks: &[Tok], own: &HashSet<String>) -> Option<Vec<usize>> {
    fn from(
        pieces: &[Piece],
        pi: usize,
        toks: &[Tok],
        ti: usize,
        own: &HashSet<String>,
        dead: &mut HashSet<(usize, usize)>,
        took: &mut [usize],
    ) -> bool {
        if dead.contains(&(pi, ti)) {
            return false;
        }
        let n = toks.len();
        let ok = match pieces.get(pi) {
            None => {
                took[ti..].fill(usize::MAX);
                toks[ti..].iter().all(Tok::article)
            }
            Some(Piece::Word(w)) => {
                let mut t = ti;
                while t < n && toks[t].article() {
                    took[t] = usize::MAX;
                    t += 1;
                }
                if t < n && toks[t].tok == w {
                    took[t] = pi;
                    from(pieces, pi + 1, toks, t + 1, own, dead, took)
                } else {
                    false
                }
            }
            Some(Piece::Slot(_)) if ti < n && own_word(&toks[ti], own) => false,
            Some(Piece::Slot(cat)) if one_word_slot(cat) => {
                if ti < n && !toks[ti].bound && !toks[ti].supplied && fills(cat, toks[ti].tok) {
                    took[ti] = pi;
                    from(pieces, pi + 1, toks, ti + 1, own, dead, took)
                } else {
                    false
                }
            }
            Some(Piece::Slot(_)) => {
                let mut tj = ti;
                let mut ok = false;
                while tj < n {
                    if toks[tj].supplied || (tj > ti && toks[tj].at != toks[tj - 1].at + 1) {
                        break;
                    }
                    took[tj] = pi;
                    tj += 1;
                    if !toks[tj - 1].bound && from(pieces, pi + 1, toks, tj, own, dead, took) {
                        ok = true;
                        break;
                    }
                }
                ok
            }
        };
        if !ok {
            dead.insert((pi, ti));
        }
        ok
    }
    let mut took = vec![usize::MAX; toks.len()];
    from(pieces, 0, toks, 0, own, &mut HashSet::new(), &mut took).then_some(took)
}

/// Whether a word is one its rule holds, written small and naming no place.
fn own_word(t: &Tok, own: &HashSet<String>) -> bool {
    t.held && !t.bound && !t.supplied && own.contains(t.tok)
}

/// Whether two words stand within [`REACH`] of each other: a letter put in,
/// taken out or changed, or two letters side by side changing places, each
/// one change.
fn near(a: &str, b: &str) -> bool {
    let (a, b) = (a.as_bytes(), b.as_bytes());
    if a.len().abs_diff(b.len()) > REACH {
        return false;
    }
    let mut rows: Vec<Vec<usize>> = vec![vec![0; b.len() + 1]; a.len() + 1];
    for (i, row) in rows.iter_mut().enumerate() {
        row[0] = i;
    }
    for (j, cell) in rows[0].iter_mut().enumerate() {
        *cell = j;
    }
    for i in 1..=a.len() {
        for j in 1..=b.len() {
            let change = usize::from(a[i - 1] != b[j - 1]);
            let mut least = (rows[i - 1][j] + 1)
                .min(rows[i][j - 1] + 1)
                .min(rows[i - 1][j - 1] + change);
            if i > 1 && j > 1 && a[i - 1] == b[j - 2] && a[i - 2] == b[j - 1] {
                least = least.min(rows[i - 2][j - 2] + 1);
            }
            rows[i][j] = least;
        }
    }
    rows[a.len()][b.len()] <= REACH
}

/// A text cut at its spaces, a text in quotes kept whole with the spaces in
/// it.
fn chunks(text: &str) -> Vec<String> {
    let chars: Vec<char> = text.chars().collect();
    let mut out: Vec<String> = Vec::new();
    let mut cur = String::new();
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        i += 1;
        if c == ' ' || c == '\t' || c == '\r' || c == '\n' {
            if !cur.is_empty() {
                out.push(std::mem::take(&mut cur));
            }
        } else if c == '"' || c == '\'' {
            cur.push(c);
            while i < chars.len() {
                let d = chars[i];
                cur.push(d);
                i += 1;
                if d == c {
                    // The tokenizer's one escape: a quote mark doubled.
                    if c == '"' && chars.get(i) == Some(&'"') {
                        cur.push('"');
                        i += 1;
                    } else {
                        break;
                    }
                }
            }
        } else {
            cur.push(c);
        }
    }
    if !cur.is_empty() {
        out.push(cur);
    }
    out
}

/// A run of the person's words as they wrote it, its last comma left out.
fn phrase(items: &[Item]) -> String {
    let mut out = String::new();
    for (i, it) in items.iter().enumerate() {
        for w in &it.written {
            if !out.is_empty() {
                out.push(' ');
            }
            out.push_str(w);
        }
        if it.comma && i + 1 < items.len() {
            out.push(',');
        }
    }
    out
}

/// The words as one sentence, with the person's end. Where the refused
/// sentence began with a capital, the sentence offered does, and the word
/// that began it loses its capital where it is the kind of word that had
/// one for its place alone.
fn written(items: &[Item], said: &Said) -> String {
    let capital = said
        .items
        .first()
        .and_then(|it| it.written.first())
        .and_then(|w| w.chars().next())
        .is_some_and(|c| c.is_ascii_uppercase());
    let mut out = String::new();
    for it in items {
        for (k, w) in it.written.iter().enumerate() {
            let mut w = w.clone();
            if capital && k == 0 {
                if out.is_empty() {
                    w = cased(&w, true);
                } else if it.head && it.lowers {
                    w = cased(&w, false);
                }
            }
            if !out.is_empty() {
                out.push(' ');
            }
            out.push_str(&w);
        }
        if it.comma {
            out.push(',');
        }
    }
    for w in &said.tail {
        out.push(' ');
        out.push_str(w);
    }
    out.push(said.end.unwrap_or('.'));
    out
}

/// A word with its first letter a capital, or a small letter where the
/// rest of the word holds no capital.
fn cased(word: &str, capital: bool) -> String {
    let mut chars = word.chars();
    let Some(first) = chars.next() else {
        return String::new();
    };
    let rest = chars.as_str();
    if capital {
        format!("{}{rest}", first.to_ascii_uppercase())
    } else if rest.chars().any(|c| c.is_ascii_uppercase()) {
        word.to_string()
    } else {
        format!("{}{rest}", first.to_ascii_lowercase())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::english::grammar::ProofKind;
    use crate::english::readings::{load_chain, reading};
    use crate::intrinsics::fold;
    use std::collections::BTreeMap;

    const PRELUDE: &str = include_str!("../../../scripts/prelude.vla");
    const ENGLISH: &str = include_str!("../../../scripts/polyglotta/english.vla");
    const ESPANOL: &str = include_str!("../../../scripts/polyglotta/espanol.vla");

    /// A phrasebook of the tests' own, so that the cases below move with no
    /// edit of a shipped one. The engine's own sentences stand beside it,
    /// `set {v:var} to {e:expr}` among them.
    const BOOK: &str = r#"
(english-vla "put {e:expr} into|in [cell] {r:cell}" (set! (range {r}) {e}))
(english-vla "put formula {f:text} into|in [cell] {r:cell}" (debug-print "formula" {f} (range {r})))
(english-vla "stamp {e:expr} into|in [cell] {r:cell}" (debug-print "stamp" {e} (range {r})))
(english-vla "work on [sheet] {s:sheet}" (debug-print "work" {s}))
(english-vla "delete sheet {s:sheet}" (debug-print "delete" {s}))
(english-vla "select sheet {s:sheet}" (debug-print "select" {s}))
(english-vla "hide sheet {s:sheet}" (debug-print "hide" {s}))
(english-vla "copy sheet {s:sheet}" (debug-print "copy" {s}))
(english-vla "turn off automatic calculation" (debug-print "off"))
(english-vla "turn on automatic calculation" (debug-print "on"))
(english-vla "label [cell] {r:cell} as {t:text}" (debug-print "label" (range {r}) {t}))
"#;

    fn book() -> Grammar {
        load_chain(PRELUDE, &[("book.vla", BOOK)]).unwrap()
    }

    fn english() -> Grammar {
        load_chain(PRELUDE, &[("english.vla", ENGLISH)]).unwrap()
    }

    fn moved(phrase: &str, past: &str) -> Repair {
        Repair::Moved {
            phrase: phrase.to_string(),
            past: past.to_string(),
        }
    }

    fn added(word: &str) -> Repair {
        Repair::Added {
            word: word.to_string(),
        }
    }

    fn removed(word: &str) -> Repair {
        Repair::Removed {
            word: word.to_string(),
        }
    }

    fn respelled(wrote: &str, read: &str) -> Repair {
        Repair::Respelled {
            wrote: wrote.to_string(),
            read: read.to_string(),
        }
    }

    fn joined(words: &str) -> Repair {
        Repair::Joined {
            words: words.to_string(),
        }
    }

    /// Whether the grammar refuses a sentence as no sentence of its own,
    /// which is the one refusal a second reading is made of.
    fn unread(g: &Grammar, sentence: &str) -> bool {
        matches!(reading(g, sentence), Side::Refused { id } if id == "english-parse-error")
    }

    /// What a second reading offers for a sentence the grammar refuses, each
    /// sentence with its repair, the lesson held to the laws first.
    fn offered(g: &Grammar, sentence: &str) -> Vec<(String, Repair)> {
        assert!(
            unread(g, sentence),
            "the grammar does not refuse {sentence:?} as no sentence"
        );
        let lesson = second_reading(g, sentence);
        if let Err(why) = held(g, sentence, &lesson) {
            panic!("{sentence}: {why}");
        }
        lesson
            .offers
            .into_iter()
            .map(|o| (o.sentence, o.repair))
            .collect()
    }

    fn one(sentence: &str, repair: Repair) -> Vec<(String, Repair)> {
        vec![(sentence.to_string(), repair)]
    }

    fn nothing() -> Vec<(String, Repair)> {
        Vec::new()
    }

    // ---- the laws ---------------------------------------------------------

    /// A sentence's words as the tokenizer makes them, its commas and its
    /// end left out.
    fn words_of(sentence: &str) -> Vec<String> {
        let text = sentence.replace(['\u{201C}', '\u{201D}'], "\"");
        match tokenize(&text) {
            Ok(toks) => toks
                .texts()
                .iter()
                .filter(|t| !matches!(t.as_str(), "." | "," | "?"))
                .cloned()
                .collect(),
            Err(_) => Vec::new(),
        }
    }

    /// Whether a word is the person's place, value or text, by the engine's
    /// own shapes.
    fn kept(tok: &str) -> bool {
        is_num_tok(tok)
            || is_str_tok(tok)
            || ref_shape_ok("cell", tok)
            || ref_shape_ok("range", tok)
            || is_color_word(tok)
    }

    /// Whether `long` is `short` with one `word` more, the order kept.
    fn one_more(long: &[String], short: &[String], word: &str) -> bool {
        long.len() == short.len() + 1
            && (0..long.len())
                .any(|i| long[i] == word && long[..i] == short[..i] && long[i + 1..] == short[i..])
    }

    /// The laws every lesson is held to, whatever it offers, read with the
    /// tokenizer and never with the tutor's own cut of the sentence: the
    /// work bounded; no more sentences than are shown, each of a form of its
    /// own; each read by the grammar, asked afresh, to the form and by the
    /// rule the offer names; and the repair the whole of the difference, so
    /// that nothing of the person's is lost and no place, value, text or
    /// name of theirs is changed.
    fn held(g: &Grammar, said: &str, lesson: &Lesson) -> Result<(), String> {
        if lesson.asked > BUDGET {
            return Err(format!("{} sentences asked", lesson.asked));
        }
        if (lesson.spent || lesson.left > 0) && !lesson.offers.is_empty() {
            return Err("an offer made where none is to be".to_string());
        }
        if lesson.offers.len() > MOST {
            return Err(format!("{} sentences offered", lesson.offers.len()));
        }
        let text = said.replace(['\u{201C}', '\u{201D}'], "\"");
        let was = words_of(said);
        for (i, offer) in lesson.offers.iter().enumerate() {
            let o = &offer.sentence;
            match reading(g, o) {
                Side::Read { rule, wrote } if rule == offer.rule && wrote == offer.wrote => {}
                other => return Err(format!("{o} is offered, and the grammar says {other:?}")),
            }
            if offer.rule.is_none() && offer.repair != Repair::Ended {
                return Err(format!("{o} is offered by no rule"));
            }
            if lesson.offers[..i].iter().any(|p| p.wrote == offer.wrote) {
                return Err(format!("{o} is a second sentence of one form"));
            }
            let is = words_of(o);
            let whole = match &offer.repair {
                Repair::Ended => *o == format!("{}.", text.trim_end()),
                Repair::Moved { phrase, past } => {
                    let (mut a, mut b) = (was.clone(), is.clone());
                    a.sort();
                    b.sort();
                    a == b
                        && was != is
                        && text.contains(phrase.as_str())
                        && text.contains(past.as_str())
                }
                Repair::Removed { word } => {
                    let w = fold(word);
                    !kept(&w) && one_more(&was, &is, &w)
                }
                Repair::Added { word } => one_more(&is, &was, word),
                Repair::Respelled { wrote, read } => {
                    let w = fold(wrote);
                    !kept(&w)
                        && was.len() == is.len()
                        && (0..was.len()).filter(|&k| was[k] != is[k]).count() == 1
                        && (0..was.len()).any(|k| was[k] == w && is[k] == *read)
                }
                // The sentence as it was written, but for the two marks.
                Repair::Joined { words } => o.replacen(&format!("\"{words}\""), words, 1) == text,
            };
            if !whole {
                return Err(format!("{o} is more than its repair, {:?}", offer.repair));
            }
            // A word written with a capital where no sentence begins is a
            // name: taken out by no repair, and read as no other word.
            if let Repair::Removed { word } | Repair::Respelled { wrote: word, .. } = &offer.repair
            {
                let begins = text.trim_start().starts_with(word.as_str());
                if word.starts_with(|c: char| c.is_ascii_uppercase()) && !begins {
                    return Err(format!("{o} changes the name {word}"));
                }
            }
        }
        Ok(())
    }

    // ---- the cases --------------------------------------------------------

    #[test]
    fn a_phrase_said_in_another_place_is_moved() {
        let g = book();
        assert_eq!(
            offered(&g, "In cell B2, put 5."),
            one("Put 5 in cell B2.", moved("In cell B2", "put 5"))
        );
        // A word and the place it names move together, and the value keeps
        // the word that stands in it.
        assert_eq!(
            offered(&g, "Into cell B2, put cell A1."),
            one(
                "Put cell A1 into cell B2.",
                moved("Into cell B2", "put cell A1")
            )
        );
        assert_eq!(
            offered(&g, "Put into cell B2 5."),
            one("Put 5 into cell B2.", moved("into cell B2", "5"))
        );
        // The person's own letters: a sentence begun small is answered small,
        // and a dropped word travels with the word after it.
        assert_eq!(
            offered(&g, "in the cell b2, put 5."),
            one("put 5 in the cell b2.", moved("in the cell b2", "put 5"))
        );
    }

    #[test]
    fn a_word_is_added_taken_out_or_read_as_a_rule_s_word() {
        let g = book();
        assert_eq!(
            offered(&g, "Put 5 cell B2."),
            one("Put 5 into cell B2.", added("into"))
        );
        assert_eq!(
            offered(&g, "Put the value 5 into cell B2."),
            one("Put 5 into cell B2.", removed("value"))
        );
        assert_eq!(
            offered(&g, "Ptu 5 into cell B2."),
            one("Put 5 into cell B2.", respelled("Ptu", "put"))
        );
        // A word of no rule, a letter or two from a rule's word that then
        // reads the sentence, is that word misspelled: the sentence less the
        // word, which the grammar reads as a text put into a cell, is not
        // offered beside it.
        assert_eq!(
            offered(&g, "Put formual \"=B2*2\" into cell B3."),
            one(
                "Put formula \"=B2*2\" into cell B3.",
                respelled("formual", "formula")
            )
        );
    }

    #[test]
    fn a_value_s_own_word_is_added_where_the_value_lacks_it() {
        let g = book();
        // The word a function word is read with is no rule's, and the rules'
        // shapes never write it: the value's own grammar holds it. Taking a
        // word out reads too, so the sentence meant is never offered alone,
        // and never left out.
        assert_eq!(
            offered(&g, "Put length cell B3 into cell B2."),
            vec![
                ("Put cell B3 into cell B2.".to_string(), removed("length")),
                (
                    "Put length of cell B3 into cell B2.".to_string(),
                    added("of")
                ),
            ]
        );
        assert_eq!(
            offered(&g, "Put month today into cell B2."),
            vec![
                ("Put today into cell B2.".to_string(), removed("month")),
                ("Put month into cell B2.".to_string(), removed("today")),
                ("Put month of today into cell B2.".to_string(), added("of")),
            ]
        );
        // Before a number the word is the number's label, and nothing is
        // applied to the number.
        assert_eq!(
            offered(&g, "Put the year 2024 into cell B2."),
            one("Put 2024 into cell B2.", removed("year"))
        );
    }

    #[test]
    fn a_sentence_with_no_end_is_given_its_end_and_nothing_more() {
        let g = book();
        assert_eq!(
            offered(&g, "Put 5 into cell B2"),
            one("Put 5 into cell B2.", Repair::Ended)
        );
        assert_eq!(
            offered(&g, "Put \"hello world\" in the cell B2 please"),
            one("Put \"hello world\" in the cell B2 please.", Repair::Ended)
        );
        // Two repairs are no offer: the place said first, and no end.
        assert_eq!(offered(&g, "In cell B2, put 5"), nothing());
        // And a sentence of any length is given its end.
        let long = format!("Put 1{} into cell B2", " plus 1".repeat(LONGEST));
        assert_eq!(offered(&g, &long), one(&format!("{long}."), Repair::Ended));
    }

    #[test]
    fn words_written_side_by_side_are_read_as_one_text() {
        let g = book();
        // The first sentence a person typed at the first demonstration, a
        // sheet's name of two words written bare.
        assert_eq!(
            offered(&g, "Work on Q1 Data."),
            one("Work on \"Q1 Data\".", joined("Q1 Data"))
        );
        // A capital is a name's, though the word is a rule's own.
        assert_eq!(
            offered(&g, "Work on To Do."),
            one("Work on \"To Do\".", joined("To Do"))
        );
        assert_eq!(
            offered(&g, "Label cell B2 as Grand Total."),
            one("Label cell B2 as \"Grand Total\".", joined("Grand Total"))
        );
    }

    #[test]
    fn two_meanings_left_are_two_sentences_and_neither_alone() {
        let g = book();
        // A letter from one word and a letter from another.
        assert_eq!(
            offered(&g, "Turn of automatic calculation."),
            [
                (
                    "Turn off automatic calculation.".to_string(),
                    respelled("of", "off")
                ),
                (
                    "Turn on automatic calculation.".to_string(),
                    respelled("of", "on")
                ),
            ]
        );
        assert_eq!(
            offered(&g, "Deleet sheet Old."),
            [
                (
                    "Delete sheet Old.".to_string(),
                    respelled("Deleet", "delete")
                ),
                (
                    "Select sheet Old.".to_string(),
                    respelled("Deleet", "select")
                ),
            ]
        );
        // A word too many, or the second word of a name: the tutor cannot
        // tell, and says both.
        assert_eq!(
            offered(&g, "Work on Sheet1 now."),
            [
                ("Work on Sheet1.".to_string(), removed("now")),
                ("Work on \"Sheet1 now\".".to_string(), joined("Sheet1 now")),
            ]
        );
    }

    #[test]
    fn what_is_not_known_is_not_offered() {
        let g = book();
        // A word the phrasebook lacks is no other word misspelled.
        assert_eq!(offered(&g, "Wipe cell B2."), nothing());
        // The place a person wrote is never taken out, nor the word that
        // names it read as a name: the sentence less its place gives a name
        // called cell a value, which the grammar reads and no one meant.
        assert!(!unread(&g, "Set cell to 5."));
        assert_eq!(offered(&g, "Set cell B2 to 5."), nothing());
        // A rule's own word is no value of its slot.
        assert_eq!(offered(&g, "Put in cell D1."), nothing());
        // A span of cells is a range wherever it stands, and no sheet's name.
        assert_eq!(offered(&g, "Work on sheet A1:C9 now."), nothing());
        // More sentences than are shown is none shown.
        // Delete it, select it, hide it or copy it.
        assert!(unread(&g, "Sheet Old."));
        let lesson = second_reading(&g, "Sheet Old.");
        assert_eq!((lesson.offers.len(), lesson.left), (0, 4));
    }

    #[test]
    fn a_text_that_is_no_one_plain_sentence_is_left_alone() {
        let g = book();
        for text in [
            "",
            ".",
            "Don't put 5 into cell B2.",
            "Put 5 into cell B2. Put 6 into cell B3.",
            "For each r in results:",
            "(set! x 5)",
        ] {
            let lesson = second_reading(&g, text);
            assert_eq!((lesson.offers.len(), lesson.asked), (0, 0), "{text:?}");
        }
        // A sentence longer than the longest read is given its end and no
        // other repair.
        let long = format!("Ptu 1{} into cell B2.", " plus 1".repeat(LONGEST));
        assert!(unread(&g, &long));
        let lesson = second_reading(&g, &long);
        assert_eq!((lesson.offers.len(), lesson.asked), (0, 0));
    }

    #[test]
    fn a_word_is_near_another_within_two_changes() {
        for (a, b, want) in [
            ("ptu", "put", true),      // two letters changing places, one change
            ("of", "off", true),       // a letter put in
            ("of", "on", true),        // a letter changed
            ("colour", "color", true), // a letter taken out
            ("formual", "formula", true),
            ("deleet", "select", true), // two letters changed
            ("wipe", "clear", false),
            ("stamp", "put", false),
            ("put", "put", true),
            ("", "ab", true),
            ("", "abc", false),
        ] {
            assert_eq!(near(a, b), want, "{a} {b}");
            assert_eq!(near(b, a), want, "{b} {a}");
        }
    }

    #[test]
    fn a_text_is_cut_at_its_spaces_and_a_text_in_quotes_kept_whole() {
        assert_eq!(
            chunks("Put \"hello  world\" into  cell B2."),
            ["Put", "\"hello  world\"", "into", "cell", "B2."]
        );
        assert_eq!(
            chunks("Say \"a \"\"b\"\" c\"."),
            ["Say", "\"a \"\"b\"\" c\"."]
        );
        assert_eq!(chunks("  "), Vec::<String>::new());
    }

    // ---- the near-miss corpus ---------------------------------------------

    /// A word with two of its letters changed places: its last two, or its
    /// first two where the last two are one letter twice.
    fn transposed(word: &str) -> Option<String> {
        if word.len() < 2 || !word.chars().all(|c| c.is_ascii_alphabetic()) {
            return None;
        }
        let lower: Vec<char> = word.to_ascii_lowercase().chars().collect();
        let n = lower.len();
        let mut t = lower.clone();
        t.swap(n - 2, n - 1);
        if t == lower {
            t.swap(n - 2, n - 1);
            t.swap(0, 1);
            if t == lower {
                return None;
            }
        }
        let mut s: String = t.into_iter().collect();
        if word.starts_with(|c: char| c.is_ascii_uppercase()) {
            s = cased(&s, true);
        }
        Some(s)
    }

    /// The classes of near miss, in the order they are made and reported.
    const CLASSES: [&str; 9] = [
        "the first word misspelled",
        "a later word of the rule misspelled",
        "the period left out",
        "a word too many",
        "a word of the rule left out",
        "the place said first",
        "the place said first and the period left out",
        "a text's quotes left out",
        "a value's of left out",
    ];

    /// The near misses of one proven sentence, each with its class: the
    /// sentence changed in one way, and once in two.
    fn near_misses(tutor: &Tutor, sentence: &str, rule: usize) -> Vec<(usize, String)> {
        let mut out: Vec<(usize, String)> = Vec::new();
        let mut words = chunks(sentence);
        let Some(last) = words.last_mut() else {
            return out;
        };
        if !last.ends_with('.') {
            return out;
        }
        last.pop();
        if last.is_empty() {
            words.pop();
        }
        let n = words.len();
        if n == 0 {
            return out;
        }
        let said = |w: &[String]| format!("{}.", w.join(" "));
        let fixed = &tutor.rule_words[rule];
        let is_fixed = |w: &str| fixed.contains(fold(w.trim_end_matches(',')).as_str());
        if let Some(t) = transposed(&words[0]) {
            let mut w = words.clone();
            w[0] = t;
            out.push((0, said(&w)));
        }
        for i in 1..n {
            if is_fixed(&words[i]) {
                if let Some(t) = transposed(&words[i]) {
                    let mut w = words.clone();
                    w[i] = t;
                    out.push((1, said(&w)));
                }
            }
        }
        out.push((2, words.join(" ")));
        // A word no phrasebook holds, at each place after the first word.
        for k in 1..=n {
            let mut w = words.clone();
            w.insert(k, "kindly".to_string());
            out.push((3, said(&w)));
        }
        for i in 1..n {
            if is_fixed(&words[i]) {
                let mut w = words.clone();
                w.remove(i);
                out.push((4, said(&w)));
            }
        }
        // The place said first: the sentence's last word with the rule's
        // words before it, where the rule's words begin them. A sentence
        // with a comma in it is a block's or a list's, and is left.
        if n >= 3 && !is_fixed(&words[n - 1]) && !sentence.contains(',') {
            let mut j = n - 1;
            while j > 1 && (is_fixed(&words[j - 1]) || fold(&words[j - 1]) == "the") {
                j -= 1;
            }
            if j < n - 1 && is_fixed(&words[j]) {
                let mut w: Vec<String> = words[j..].to_vec();
                let k = w.len() - 1;
                w[k].push(',');
                w[0] = cased(&w[0], true);
                let mut rest: Vec<String> = words[..j].to_vec();
                rest[0] = cased(&rest[0], false);
                w.extend(rest);
                out.push((5, said(&w)));
                out.push((6, w.join(" ")));
            }
        }
        // A text of two or three plain words, written without its quotes.
        for i in 1..n {
            let (word, comma) = match words[i].strip_suffix(',') {
                Some(word) => (word, ","),
                None => (words[i].as_str(), ""),
            };
            let Some(inner) = word.strip_prefix('"').and_then(|w| w.strip_suffix('"')) else {
                continue;
            };
            let parts: Vec<&str> = inner.split(' ').collect();
            let plain = |p: &&str| !p.is_empty() && p.chars().all(|c| c.is_ascii_alphanumeric());
            if (2..=3).contains(&parts.len()) && parts.iter().all(plain) {
                let mut w = words.clone();
                w[i] = format!("{inner}{comma}");
                out.push((7, said(&w)));
            }
        }
        // A function word without the word it is read with.
        for i in 1..n.saturating_sub(1) {
            if fold(&words[i + 1]) == "of" && tutor.g.fn_of_target(&words[i]).is_some() {
                let mut w = words.clone();
                w.remove(i + 1);
                out.push((8, said(&w)));
            }
        }
        out
    }

    /// What a corpus's near misses came to, a class a row.
    #[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
    struct Row {
        /// The near misses made.
        made: usize,
        /// Those the grammar reads, to the proven sentence's form or another.
        read: usize,
        /// Those it refuses with a lesson of its own.
        other: usize,
        /// Those it refuses as no sentence, which are the tutor's: answered
        /// with the proven sentence alone,
        alone: usize,
        /// with it among two or three,
        among: usize,
        /// with nothing, there being more forms than are shown,
        many: usize,
        /// with nothing,
        none: usize,
        /// with one sentence that is not the proven one,
        wrong: usize,
        /// with two or three, the proven one not among them,
        astray: usize,
        /// or with nothing, the budget spent.
        spent: usize,
    }

    /// Every proven sentence of a grammar that a rule reads, or only those a
    /// rule of one phrasebook of its chain reads, changed each way; every
    /// lesson held to the laws; and what they came to. The rows are written
    /// to the file `FRAZARO_TUTOR_OUT` names, where it names one.
    fn corpus(g: &Grammar, only: Option<&str>) -> ([Row; 9], usize) {
        let tutor = Tutor::new(g);
        let mut parser = Parser::new(g);
        let mut rows = [Row::default(); 9];
        let mut seen: HashSet<String> = HashSet::new();
        let mut most = 0;
        let mut lines: Vec<String> = Vec::new();
        for proof in g.proofs() {
            if proof.kind != ProofKind::Success || !seen.insert(fold(&proof.sentence)) {
                continue;
            }
            let Side::Read {
                rule: Some(pattern),
                wrote,
            } = reading_by(&mut parser, g, &proof.sentence)
            else {
                continue;
            };
            let Some(rule) = g.rules().iter().position(|r| r.text == pattern) else {
                continue;
            };
            if only.is_some_and(|book| g.rules()[rule].source != book) {
                continue;
            }
            for (class, said) in near_misses(&tutor, &proof.sentence, rule) {
                let row = &mut rows[class];
                row.made += 1;
                let outcome = match reading_by(&mut parser, g, &said) {
                    Side::Read { .. } => {
                        row.read += 1;
                        continue;
                    }
                    Side::Refused { id } if id != "english-parse-error" => {
                        row.other += 1;
                        continue;
                    }
                    Side::Refused { .. } => {
                        let lesson = tutor.second_reading(&said);
                        if let Err(why) = held(g, &said, &lesson) {
                            panic!("{said}: {why}");
                        }
                        most = most.max(lesson.asked);
                        let right = lesson.offers.iter().any(|o| o.wrote == wrote);
                        let (count, word) = if lesson.spent {
                            (&mut row.spent, "spent")
                        } else if lesson.left > 0 {
                            (&mut row.many, "many")
                        } else {
                            match (lesson.offers.len(), right) {
                                (0, _) => (&mut row.none, "none"),
                                (1, true) => (&mut row.alone, "alone"),
                                (1, false) => (&mut row.wrong, "wrong"),
                                (_, true) => (&mut row.among, "among"),
                                (_, false) => (&mut row.astray, "astray"),
                            }
                        };
                        *count += 1;
                        let offers: Vec<String> = lesson
                            .offers
                            .iter()
                            .map(|o| format!("{}\t{:?}", o.sentence, o.repair))
                            .collect();
                        format!("{word}\t{}", offers.join("\t"))
                    }
                };
                lines.push(format!(
                    "{}\t{said}\t{}\t{outcome}",
                    CLASSES[class], proof.sentence
                ));
            }
        }
        if let Ok(path) = std::env::var("FRAZARO_TUTOR_OUT") {
            std::fs::write(path, lines.join("\n")).unwrap();
        }
        (rows, most)
    }

    fn table(rows: &[Row; 9], most: usize) -> String {
        let mut out = String::new();
        let mut all = BTreeMap::new();
        for (class, r) in CLASSES.iter().zip(rows) {
            out.push_str(&format!(
                "{class}: made {}, read {}, another lesson {}; alone {}, among {}, many {}, none {}, wrong {}, astray {}, spent {}\n",
                r.made, r.read, r.other, r.alone, r.among, r.many, r.none, r.wrong, r.astray, r.spent
            ));
            *all.entry("the tutor's").or_insert(0) +=
                r.alone + r.among + r.many + r.none + r.wrong + r.astray + r.spent;
            *all.entry("alone").or_insert(0) += r.alone;
            *all.entry("among").or_insert(0) += r.among;
        }
        out.push_str(&format!(
            "{all:?}; the most sentences asked for one, {most}\n"
        ));
        out
    }

    /// The English phrasebook's floors, a class a row: the near misses the
    /// tutor answers with the proven sentence alone, and with it among two
    /// or three. A floor is raised when a count rises.
    const FLOORS: [(usize, usize); 9] = [
        (724, 9),
        (2255, 5),
        (760, 0),
        (3939, 869),
        (1515, 271),
        (353, 2),
        (0, 0),
        (14, 1),
        (31, 17),
    ];

    #[test]
    fn the_near_misses_of_the_proven_sentences_are_answered_with_them() {
        let g = english();
        let (rows, most) = corpus(&g, None);
        let said = table(&rows, most);
        println!("{said}");
        for ((class, row), (alone, among)) in CLASSES.iter().zip(&rows).zip(FLOORS) {
            // One sentence that is not the proven one turns a meaning over,
            // and the work stays inside its bound.
            assert_eq!(
                (row.wrong, row.astray, row.spent),
                (0, 0, 0),
                "{class}\n{said}"
            );
            assert!(
                row.alone >= alone,
                "{class}: alone {} of {alone}\n{said}",
                row.alone
            );
            assert!(
                row.alone + row.among >= alone + among,
                "{class}: shown {} of {}\n{said}",
                row.alone + row.among,
                alone + among
            );
        }
        // Two repairs are no offer.
        assert_eq!((rows[6].alone, rows[6].among), (0, 0), "{said}");
    }

    #[test]
    fn an_edition_is_tutored_by_its_own_phrasebook() {
        // The Spanish edition's chain, and the sentences its own rules read:
        // nothing of the tutor is English's but the engine's own words.
        let g = load_chain(
            PRELUDE,
            &[("english.vla", ENGLISH), ("espanol.vla", ESPANOL)],
        )
        .unwrap();
        let (rows, most) = corpus(&g, Some("espanol.vla"));
        let said = table(&rows, most);
        println!("{said}");
        let (mut alone, mut shown, mut asked) = (0, 0, 0);
        for (class, row) in CLASSES.iter().zip(&rows) {
            assert_eq!(
                (row.wrong, row.astray, row.spent),
                (0, 0, 0),
                "{class}\n{said}"
            );
            alone += row.alone;
            shown += row.alone + row.among;
            asked += row.alone + row.among + row.many + row.none;
        }
        assert!(asked > 0 && alone * 2 > asked && shown > alone, "{said}");
    }
}
