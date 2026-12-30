//! The second reading (LE.12, its first two slices and what the second
//! found): a sentence the grammar
//! has refused, read again by what each of its words can be, and answered
//! with the sentences that work, written in the person's own words. The
//! port's own for now; the reference follows it, held to what this module
//! writes.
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
//!   side by side and the word is no name, and it is read as no other word
//!   but one that names that place too, in some rule, and stands within
//!   reach of it (`Put 5 to B2.`, `to` and `in` both writing a cell after
//!   them; `from` is out of reach of both). A number, a text, a place by its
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
//!   (`sum of`), which no rule's shape writes; a word read as another within
//!   two changes of a letter, two letters changing places counted as one: a
//!   fixed word of a rule, the word a block's first line begins with, the
//!   engine's or a phrasebook's for it, or, a word the phrasebook does not
//!   hold, a word a value is said with
//!   (`averge`, `rde`, `pluss`); and words written side by side read as one
//!   text, in quotes.
//! - *No sentence is turned around* (the second slice). The words that
//!   negate are the reference's table (`IsNegatingWord`, exported with the
//!   other word tables), the words a loaded phrasebook says negate in its
//!   own language (`(negating-word "nunca")`, kept by the grammar), and a
//!   phrasebook's word for a word of the table (`keyword-alias`); and a
//!   sentence less one of them is its opposite.
//!   So such a word, written bare, is taken out by no repair, read
//!   as no other word, part of no text joined, and begins nothing a slot
//!   holds, where it would be a name. A word the phrasebook does not hold
//!   is taken for one misspelled where it is that word with two letters
//!   changed places, or a letter from one of five letters or more
//!   ([`mistyped`]): it is not taken out either, it begins nothing a slot
//!   holds and no text joined, and it is read as that word, where a rule
//!   says it, or as a word as near, and as none farther. A letter from a
//!   word that negates it may still be a word of its own (`rent`, a letter
//!   from `arent`), so after a name's first word it is the name's (`Old
//!   rent`). No other word is read as one that negates. A rule's own word that
//!   negates is added where it is missing, as any word of a rule is, which
//!   contradicts nothing a person wrote. And no word is read as the word it
//!   is with two letters before it (`unhide`, `hide`), whatever the letters.
//! - *A block's body is read alone.* The statement a block's first line
//!   holds after its comma (`If B2 is 5, ptu 1 into C2.`) is found by
//!   asking the grammar the sentence as it was written: the engine says
//!   where the statement no rule reads began (`Parser::unread_at`). The
//!   words before it stand as they were written, in every sentence asked,
//!   and the repairs are the statement's.
//! - *The most that is known, and no more.* The sentences the grammar reads
//!   are gathered by what they come to. One form: its sentence, the earlier
//!   rule's. Two or three: every one, and none alone. More, or none: no
//!   sentence, and the refusal stands as it does.
//!
//! A word a rule supplies, added or read in a misspelled word's place, is
//! offered only where the grammar reads the sentence by a rule that supplied
//! it; and no sentence the grammar reads by no rule is offered but the
//! sentence given its end, the engine reading any one word as an action's
//! name. And the work is bounded: of a statement longer than [`LONGEST`]
//! words only a word the phrasebook does not hold is read, as a word within
//! reach of it, which asks a sentence a word, and nothing is moved, taken
//! out, added or joined; and past [`BUDGET`] sentences asked no offer is
//! made at all.
//!
//! What these slices leave: the words of a lesson, which are the message
//! catalogue's and no code's; the names a program has made, which a reading
//! inside a program would keep as values; a rule's word said through a
//! phrasebook's alias, which is matched as the person wrote it and so fills
//! no shape; and the refusal itself, which says nothing of this until the
//! reference does (SD-18).

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};

use super::act::OPENERS;
use super::grammar::Grammar;
use super::matcher::{is_num_tok, is_str_tok, is_word_tok, ref_shape_ok, Parser};
use super::readings::{reading_by, Side};
use super::tokenize::tokenize;
use super::words::{color_words, expr_op_words, is_color_word, is_negating_word, negating_words};

/// The sentences one second reading may ask of the grammar. Past it no
/// offer is made, and the refusal stands as it does.
pub const BUDGET: usize = 64;

/// The longest sentence every repair is tried on, in words as the grammar
/// counts them. A longer one is read for a word the phrasebook does not
/// hold alone, which is read as a word within reach of it.
pub const LONGEST: usize = 32;

/// The most sentences offered, each of a form of its own.
pub const MOST: usize = 3;

/// How far a misspelled word may stand from the fixed word it is read as:
/// changes of a letter, two letters changing places counted as one.
pub const REACH: usize = 2;

/// The word the engine reads a function word with (`sum of`), which is the
/// value grammar's own and no rule's.
const OF: &str = "of";

/// The refusal a second reading is made of: no sentence the grammar knows.
const UNREAD: &str = "english-parse-error";

/// The letters a word that undoes another stands before it with (`unhide`,
/// `deselect`, `inactive`): a word is never read as the word it is with so
/// many letters before it, or less them, the one being no misspelling of
/// the other. A front of three letters is out of [`REACH`].
const FRONT: usize = 2;

/// The shortest word that negates which a word one change from it is taken
/// for. Under it only two letters changing places are, a shorter word
/// being one change from too many words that negate nothing (`not` from
/// `now`, `note` and `hot`).
const MISTYPED: usize = 5;

/// How far a word taken for a word that negates, misspelled, stands from
/// it: one change, by [`mistyped`]. It is read as no word farther.
const TAKEN: usize = 1;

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
    /// The words a block's head holds before the statement the grammar
    /// refused (`If B2 is 5,`), which stand in every offer as they were
    /// written: the second reading is made of the words after them.
    pub carried: usize,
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
    /// A word that negates, written bare, or one written with two of its
    /// letters changed places ([`misplaced`]), which is no other word: it is
    /// taken out by no repair, part of no text joined, and begins nothing
    /// a slot holds.
    negates: bool,
    /// A word the phrasebook does not hold, taken for a word that negates,
    /// misspelled ([`mistyped`]): it is taken out by no repair, begins
    /// nothing a slot holds and no text joined, and is read as that word or
    /// as a word as near, and no other. Where it is a letter from the word
    /// and no two changed places it may be a word of its own (`rent` is a
    /// letter from `arent`), and stands in a text joined or a slot's value
    /// after its first word.
    nearly: bool,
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
            negates: false,
            nearly: false,
        }
    }

    /// A word read in the place of the word a person wrote: its dropped
    /// words, its comma and its place at the sentence's start are theirs.
    fn over(mut self, wrote: &Item) -> Item {
        let word = self.written.pop().unwrap_or_default();
        self.written = wrote.written.clone();
        if let Some(last) = self.written.last_mut() {
            *last = word;
        }
        self.comma = wrote.comma;
        self.head = wrote.head;
        self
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
    /// A word that negates, written bare, or a word taken for one,
    /// misspelled: it begins nothing a slot holds, where it would be a name
    /// or a value's first word and no word of the sentence's own.
    negates: bool,
}

impl Tok<'_> {
    /// A word the matcher steps over before a fixed word (`skip_articles`).
    fn article(&self) -> bool {
        !self.supplied && article(self.tok)
    }
}

/// The refused sentence, cut as the tokenizer cuts it.
struct Said {
    /// The words a block's head holds before the statement the grammar
    /// refused, written into every sentence asked as they stand.
    head: Vec<Item>,
    /// The words read a second time: the sentence's, or the statement's
    /// after a block's head.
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
    /// Where the statement begins that the grammar refuses as no sentence,
    /// by the engine's own count of the sentence's tokens: the sentence
    /// asked once as it was written. Nothing where the grammar reads the
    /// sentence, or refuses it with a lesson of its own.
    fn unread_from(&mut self, sentence: &str) -> usize {
        let side = reading_by(self.parser, self.g, sentence);
        let at = match &side {
            Side::Refused { id } if id == UNREAD => self.parser.unread_at,
            _ => 0,
        };
        self.asked.insert(sentence.to_string(), side);
        at
    }

    /// The candidates the grammar reads, each by a rule that offered it: a
    /// sentence the grammar reads by another rule is another sentence, and
    /// one it reads by no rule is no offer, but a sentence given its end.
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
            if at.is_none() && c.repair != Repair::Ended {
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
    /// The words a value is said with, which no rule's shape writes: the
    /// function words, the function phrases' words, the colors and the
    /// words an operation is said with, in their order.
    value_words: Vec<String>,
    /// The words a block's first line begins with: a phrasebook's own for
    /// the engine's, a dialect's `si`, and then the engine's.
    openers: Vec<String>,
    /// The words that negate: the reference's table, the words a loaded
    /// phrasebook says negate in its own language (`negating-word`), and a
    /// phrasebook's word for a word of the table (`keyword-alias`), in
    /// that order.
    negating: Vec<String>,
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
            value_words: Vec::new(),
            openers: Vec::new(),
            negating: negating_words().to_vec(),
        };
        for word in g.negating_words() {
            if !tutor.negating.contains(word) {
                tutor.negating.push(word.clone());
            }
        }
        for (word, canonical) in g.keyword_aliases() {
            if OPENERS.contains(&canonical) && is_word_tok(word) {
                tutor.openers.push(word.to_string());
            }
            // A dialect's word for `not` is rewritten to it before a rule
            // is read, and negates as it does.
            if is_negating_word(canonical) && !tutor.negating.iter().any(|w| w == word) {
                tutor.negating.push(word.to_string());
            }
        }
        tutor
            .openers
            .extend(OPENERS.iter().map(|word| word.to_string()));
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
        let mut valued: Vec<String> = Vec::new();
        for shown in g.fn_display() {
            if let Some(word) = shown.split(' ').next() {
                tutor.held.insert(word.to_string());
                tutor.value_first.insert(word.to_string());
                valued.push(word.to_string());
            }
        }
        for phrase in g.phrases() {
            tutor.held.extend(phrase.words.iter().cloned());
            tutor.value_first.extend(phrase.words.first().cloned());
            valued.extend(phrase.words.iter().cloned());
            for item in &phrase.clause {
                if is_word_tok(item) {
                    tutor.held.insert(item.clone());
                    valued.push(item.clone());
                }
            }
        }
        // A color and the word an operation is said with (`plus`) are a
        // value's words too, the engine's own; and the second is a word
        // held as a rule's is, no misspelling of a word near it (`blue`).
        valued.extend(color_words().iter().cloned());
        valued.extend(expr_op_words().iter().cloned());
        tutor.held.extend(expr_op_words().iter().cloned());
        for word in valued {
            if is_word_tok(&word) && !tutor.value_words.contains(&word) {
                tutor.value_words.push(word);
            }
        }
        tutor
    }

    /// Whether a word is one that negates: the reference's table's, or
    /// the loaded phrasebooks' own.
    fn negating(&self, tok: &str) -> bool {
        self.negating.iter().any(|word| word == tok)
    }

    /// Whether a word is taken for a word that negates, misspelled: a word
    /// the phrasebook does not hold, a change from a word that negates
    /// ([`Tutor::mistyped`]).
    fn nearly(&self, tok: &str) -> bool {
        !self.held.contains(tok) && is_word_tok(tok) && self.mistyped(tok)
    }

    /// Whether a word negates as a person wrote it bare: a word that
    /// negates, or one taken for it with two letters changed places, which
    /// is no word of its own.
    fn negates(&self, tok: &str) -> bool {
        self.negating(tok) || (self.nearly(tok) && self.misplaced(tok))
    }

    /// Whether a word a person wrote may be read as another: the two within
    /// [`REACH`] and not one word, and neither the other with [`FRONT`]
    /// letters before it. A word that negates is read as no other word, so
    /// that none is lost; a word is read as one that negates only where it
    /// is taken for that very word, misspelled, so that none is written
    /// that a person did not write; and a word so taken is read as no word
    /// farther from it than the word that negates is.
    fn reads_as(&self, wrote: &Item, read: &str) -> bool {
        let tok = wrote.tok();
        if tok == read || self.negating(tok) || fronted(tok, read) {
            return false;
        }
        if self.negating(read) {
            return wrote.nearly && taken_for(tok, read);
        }
        if wrote.nearly {
            return changes(tok, read) <= TAKEN;
        }
        near(tok, read)
    }

    /// Whether a word is taken for a word that negates, misspelled: one
    /// change from one of [`MISTYPED`] letters or more, or a shorter one of
    /// three or more with two of its letters changed places (`nto`).
    fn mistyped(&self, tok: &str) -> bool {
        self.negating.iter().any(|word| taken_for(tok, word))
    }

    /// Whether a word is a word that negates with two of its letters
    /// changed places (`nto`, `nevre`): the one misspelling that makes a
    /// word of no other, where a letter changed makes `ever` of `never` and
    /// `rent` of `arent`.
    fn misplaced(&self, tok: &str) -> bool {
        self.negating
            .iter()
            .any(|word| word.len() >= 3 && swapped(tok, word))
    }

    pub fn second_reading(&self, sentence: &str) -> Lesson {
        let mut lesson = Lesson::default();
        let Some(mut said) = self.said(sentence) else {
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
        if said.end.is_some() {
            // The body a block's head holds on its line (`If B2 is 5, ...`)
            // is read a second time alone, the head standing as written.
            // Where the body begins is the engine's to say: the sentence is
            // asked as it was written, and the statement no rule reads
            // begins where the engine stopped.
            let begun = asking.unread_from(&said.text);
            if let Some(from) = item_at(&said.items, begun).filter(|&from| from > 0) {
                said.head = said.items.drain(..from).collect();
                lesson.carried = from;
            }
        }
        let found: Vec<Found> = if said.end.is_none() {
            // A sentence with no end is given its end and nothing more: one
            // repair an offer.
            asking.read(self.ended(&said))
        } else {
            // A statement longer than the bound is read for its misspelled
            // word and for nothing else: a word the phrasebook does not
            // hold makes a sentence or two to ask, where a phrase moved
            // makes one for every three places of the statement, and a
            // word it holds read as another one for each time it is said.
            let long = said.items.len() > LONGEST;
            let unheld = |k: usize| said.items[k].reading == Reading::Unheld;
            let mut read_as = self.respelled(&said);
            if long {
                read_as.retain(|c| c.word.is_some_and(unheld));
            }
            // A word no rule holds, which the grammar reads as a rule's own
            // word a letter or two away, is that word misspelled, and no
            // reading that keeps it as it was written stands beside that.
            let respelled = asking.read(read_as);
            let misspelled: Vec<usize> = respelled
                .iter()
                .filter_map(|f| f.word)
                .filter(|&k| unheld(k))
                .collect();
            if !misspelled.is_empty() {
                respelled
                    .into_iter()
                    .filter(|f| f.word.is_some_and(|k| misspelled.contains(&k)))
                    .collect()
            } else if long {
                Vec::new()
            } else {
                let mut found = asking.read(self.moved(&said));
                found.extend(asking.read(self.one_word(&said)));
                found.extend(asking.read(self.joined(&said)));
                found.extend(respelled);
                found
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
                negates: false,
                nearly: false,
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
            // A word written with a capital where no sentence begins is a
            // name's, and negates nothing.
            it.negates = it.reading.plain() && self.negates(it.tok());
            it.nearly = it.reading.plain() && self.nearly(it.tok());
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
            head: Vec::new(),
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
            // A word that negates is the sentence's meaning, and stays; a
            // word taken for one, misspelled, stays with it.
            if base[k].negates || base[k].nearly {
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
                            negates: false,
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

    /// A plain word read as another within [`REACH`] ([`reads_as`]): as a
    /// fixed word of a rule, where the rule's shape is then filled, a word
    /// that names the place after it only as another that names it; as a
    /// word a block's first line begins with, where it begins the
    /// statement; and, a word the phrasebook does not hold, as a word a
    /// value is said with, where some rule's shape is then filled.
    fn respelled(&self, said: &Said) -> Vec<Candidate> {
        let base = &said.items;
        let toks = view(base, false);
        let mut out: Vec<Candidate> = Vec::new();
        let plain = |it: &Item| it.reading.plain() && !article(it.tok());
        let free = |it: &Item| plain(it) && !it.bound;
        // A rule's word before the place it names (`to` before `B2`) is
        // read as another only where that word names the place too, in
        // some rule: the place keeps a word of its own, and the two stay
        // side by side.
        let names = |word: &str, k: usize| {
            base.get(k + 1).is_some_and(|place| {
                self.keywords
                    .get(word)
                    .is_some_and(|cats| cats.iter().any(|cat| ref_shape_ok(cat, place.tok())))
            })
        };
        let read_as = |it: &Item, word: &str| Repair::Respelled {
            wrote: it.text().to_string(),
            read: word.to_string(),
        };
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
                    if !plain(it) || (it.bound && !names(word, k)) || !self.reads_as(it, word) {
                        continue;
                    }
                    let mut with = toks.clone();
                    with[k].tok = word;
                    with[k].supplied = true;
                    if self.fits(shape, &with).is_none() {
                        continue;
                    }
                    let mut items = base.clone();
                    items[k] = Item::supplied(word).over(it);
                    propose(
                        &mut out,
                        written(&items, said),
                        read_as(it, word),
                        Some(k),
                        shape.rule,
                    );
                }
            }
        }
        // The word a block's first line begins with is the engine's own,
        // or a phrasebook's word for it, and no rule's shape writes it: the
        // statement's first word read as one, the phrasebook's before the
        // engine's, and the rest asked as it stands.
        if let Some(it) = base.first().filter(|it| free(it)) {
            for word in &self.openers {
                if !self.reads_as(it, word) {
                    continue;
                }
                let mut items = base.clone();
                items[0] = Item::supplied(word).over(it);
                let sentence = written(&items, said);
                if out.iter().all(|c| c.sentence != sentence) {
                    out.push(Candidate {
                        sentence,
                        repair: read_as(it, word),
                        word: Some(0),
                        by: Vec::new(),
                    });
                }
            }
        }
        // A word a value is said with is the value grammar's, and no rule's
        // shape writes it either: a word the phrasebook does not hold read
        // as one, where the words then fill some rule's shape.
        for (k, it) in base.iter().enumerate() {
            if it.reading != Reading::Unheld || !free(it) {
                continue;
            }
            for word in &self.value_words {
                if !self.reads_as(it, word) {
                    continue;
                }
                let mut read = Item::valued(word).over(it);
                read.reading = self.reading_of(std::slice::from_ref(word));
                read.opens = self.value_first.contains(word);
                let mut items = base.clone();
                items[k] = read;
                let with = view(&items, false);
                let by = self.begun_by(&with, |s| self.fits(s, &with).is_some());
                let sentence = written(&items, said);
                if by.is_empty() || out.iter().any(|c| c.sentence == sentence) {
                    continue;
                }
                out.push(Candidate {
                    sentence,
                    repair: read_as(it, word),
                    word: Some(k),
                    by,
                });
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
                // A word that negates, written bare, is part of no name,
                // and a word taken for one, misspelled, begins none.
                let negated = run.iter().any(|it| it.negates) || run[0].nearly;
                if !whole || parted || !named || marked || negated {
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
            negates: it.negates || it.nearly,
        })
        .collect()
}

/// The word a token begins, by the token's place as the engine counts the
/// sentence's tokens, from 1: none where the token begins no word.
fn item_at(items: &[Item], tok: usize) -> Option<usize> {
    let mut at = 1;
    for (i, it) in items.iter().enumerate() {
        if at == tok {
            return Some(i);
        }
        at += it.toks.len() + usize::from(it.comma);
    }
    None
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
/// naming no place: a rule's `in` is its `in`, and no value. A word that
/// negates, or a word taken for one, misspelled, begins nothing a slot
/// holds, a sheet called `never` or a value beginning `not`: it stands
/// where the shape writes the word itself, or after the first word of a
/// value or a clause, which the grammar reads as it reads them. It proves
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
            Some(Piece::Slot(_)) if ti < n && (own_word(&toks[ti], own) || toks[ti].negates) => {
                false
            }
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

/// Whether one word is the other with [`FRONT`] letters before it, as
/// `unhide` is `hide`.
fn fronted(a: &str, b: &str) -> bool {
    let (long, short) = if a.len() > b.len() { (a, b) } else { (b, a) };
    long.len() == short.len() + FRONT && long.ends_with(short)
}

/// Whether a word is taken for this word that negates, misspelled.
fn taken_for(tok: &str, word: &str) -> bool {
    let n = word.len();
    tok != word
        && ((n >= MISTYPED && changes(tok, word) == TAKEN) || (n >= 3 && swapped(tok, word)))
}

/// Whether one word is the other with two letters side by side changed
/// places.
fn swapped(a: &str, b: &str) -> bool {
    let (a, b) = (a.as_bytes(), b.as_bytes());
    a.len() == b.len()
        && (1..a.len()).any(|i| {
            a[i - 1] == b[i]
                && a[i] == b[i - 1]
                && a[i] != a[i - 1]
                && a[..i - 1] == b[..i - 1]
                && a[i + 1..] == b[i + 1..]
        })
}

/// Whether two words stand within [`REACH`] of each other.
fn near(a: &str, b: &str) -> bool {
    a.len().abs_diff(b.len()) <= REACH && changes(a, b) <= REACH
}

/// The changes between two words: a letter put in, taken out or changed, or
/// two letters side by side changing places, each one change.
fn changes(a: &str, b: &str) -> usize {
    let (a, b) = (a.as_bytes(), b.as_bytes());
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
    rows[a.len()][b.len()]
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

/// The words as one sentence, with the person's end, after the words a
/// block's head holds, which stand as they were written. Where the refused
/// sentence began with a capital, the sentence offered does, and the word
/// that began it loses its capital where it is the kind of word that had
/// one for its place alone.
fn written(items: &[Item], said: &Said) -> String {
    let capital = said.head.is_empty()
        && said
            .items
            .first()
            .and_then(|it| it.written.first())
            .and_then(|w| w.chars().next())
            .is_some_and(|c| c.is_ascii_uppercase());
    let mut out = phrase(&said.head);
    if said.head.last().is_some_and(|it| it.comma) {
        out.push(',');
    }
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

    /// The rules the second slice's cases read, over the tests' phrasebook:
    /// a rule that says a word that negates beside the rule without it, two
    /// rules a word that negates parts, a rule of fixed words beside the
    /// engine's own `show`, and a color's place.
    const MORE: &str = r#"
(english-vla "make [cell] {r:cell} bold" (debug-print "bold" (range {r})))
(english-vla "make [cell] {r:cell} not bold" (debug-print "plain" (range {r})))
(english-vla "sort {r:range} with a header" (debug-print "with" (range {r})))
(english-vla "sort {r:range} without a header" (debug-print "without" (range {r})))
(english-vla "show gridlines" (debug-print "gridlines"))
(english-vla "color [cell] {r:cell} {c:color}" (debug-print "color" (range {r}) {c}))
"#;

    fn more() -> Grammar {
        load_chain(PRELUDE, &[("book.vla", BOOK), ("more.vla", MORE)]).unwrap()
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
        let tutor = Tutor::new(g);
        let lesson = tutor.second_reading(sentence);
        if let Err(why) = held(&tutor, sentence, &lesson) {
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

    /// The words of a sentence that a person wrote bare: written small or
    /// beginning the sentence, and no text in quotes. Read from the
    /// sentence's own spaces, and never from the tutor's cut of it.
    fn bare(sentence: &str) -> Vec<String> {
        let text = sentence.replace(['\u{201C}', '\u{201D}'], "\"");
        chunks(&text)
            .iter()
            .enumerate()
            .filter(|(i, part)| {
                !part.starts_with('"')
                    && (*i == 0 || !part.starts_with(|c: char| c.is_ascii_uppercase()))
            })
            .map(|(_, part)| fold(part.trim_end_matches(['.', ',', '!', '?'])))
            .collect()
    }

    /// Whether a word negates under a grammar: a word of the reference's
    /// table, a word a loaded phrasebook says negates, or a phrasebook's
    /// word for one of the table's. Read from the grammar, and never from
    /// the tutor's own list.
    fn negating(g: &Grammar, word: &str) -> bool {
        is_negating_word(word)
            || g.negating_words().iter().any(|w| w == word)
            || g.keyword_alias(word).is_some_and(is_negating_word)
    }

    /// The words a grammar's phrasebooks say negate beside the table's: a
    /// word one declares, and a phrasebook's word for a word of the table.
    fn own_negating(g: &Grammar) -> Vec<String> {
        let mut out: Vec<String> = g.negating_words().to_vec();
        for (word, canonical) in g.keyword_aliases() {
            if is_negating_word(canonical) && !out.iter().any(|w| w == word) {
                out.push(word.to_string());
            }
        }
        out.retain(|w| !is_negating_word(w));
        out
    }

    /// The words that negate among a sentence's bare words, in the order
    /// of their letters.
    fn negators(g: &Grammar, sentence: &str) -> Vec<String> {
        let mut out: Vec<String> = bare(sentence)
            .into_iter()
            .filter(|w| negating(g, w))
            .collect();
        out.sort();
        out
    }

    /// The laws every lesson is held to, whatever it offers, read with the
    /// tokenizer and never with the tutor's own cut of the sentence: the
    /// work bounded; no more sentences than are shown, each of a form of its
    /// own; each read by the grammar, asked afresh, to the form and by the
    /// rule the offer names; the repair the whole of the difference, so
    /// that nothing of the person's is lost and no place, value, text or
    /// name of theirs is changed; and no sentence turned around ([`turned`]).
    fn held(tutor: &Tutor, said: &str, lesson: &Lesson) -> Result<(), String> {
        let g = tutor.g;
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
            if let Some(why) = turned(tutor, &text, offer) {
                return Err(format!("{o} {why}, {:?}", offer.repair));
            }
        }
        Ok(())
    }

    /// How an offer turns a sentence around, where it does. The words that
    /// negate, written bare, are the offer's as they were the person's: none
    /// is taken out, none is read as another word, none is put into a text
    /// in quotes, and the offer holds one more only where a rule's own word
    /// was missing and is added, or where the person wrote that very word
    /// misspelled. A word the phrasebook does not hold that is taken for
    /// one misspelled is not taken out either, begins no text in quotes,
    /// and is read as that word or as a word as near, and no other. And no
    /// word is read as the word it is with two letters before it.
    fn turned(tutor: &Tutor, text: &str, offer: &Offer) -> Option<&'static str> {
        let g = tutor.g;
        let mut had = negators(g, text);
        let has = negators(g, &offer.sentence);
        // A word of the sentence, as the tutor is to take it.
        let small = |word: &str| {
            text.trim_start().starts_with(word)
                || !word.starts_with(|c: char| c.is_ascii_uppercase())
        };
        match &offer.repair {
            Repair::Ended | Repair::Moved { .. } => {}
            Repair::Added { word } => {
                if negating(g, word) {
                    had.push(word.clone());
                }
            }
            Repair::Removed { word } => {
                let w = fold(word);
                if small(word) && (negating(g, &w) || tutor.nearly(&w)) {
                    return Some("takes out a word that negates");
                }
            }
            Repair::Respelled { wrote, read } => {
                let w = fold(wrote);
                if fronted(&w, read) {
                    return Some("reads a word as the word it undoes");
                }
                if small(wrote) && negating(g, &w) {
                    return Some("reads a word that negates as another word");
                }
                let taken = small(wrote) && tutor.nearly(&w);
                if negating(g, read) {
                    if !taken || !taken_for(&w, read) {
                        return Some("reads a word as one that negates");
                    }
                    had.push(read.clone());
                } else if taken && changes(&w, read) > TAKEN {
                    return Some("reads a word taken for one that negates as a word farther");
                }
            }
            Repair::Joined { words } => {
                let mut parts = words.split(' ');
                let first = parts.next().unwrap_or("");
                let w = fold(first);
                if (small(first) && (tutor.negates(&w) || tutor.nearly(&w)))
                    || parts.any(|p| {
                        !p.starts_with(|c: char| c.is_ascii_uppercase()) && tutor.negates(&fold(p))
                    })
                {
                    return Some("puts a word that negates into a text");
                }
            }
        }
        had.sort();
        if had != has {
            return Some("loses or gains a word that negates");
        }
        // A word taken for one that negates stands in the offer as it was
        // written, wherever it stands, but where the repair reads it.
        let read: Option<String> = match &offer.repair {
            Repair::Respelled { wrote, .. } => Some(fold(wrote)),
            _ => None,
        };
        let there = offer.sentence.to_ascii_lowercase();
        let lost = bare(text)
            .iter()
            .any(|w| tutor.nearly(w) && read.as_ref() != Some(w) && !there.contains(w.as_str()));
        lost.then_some("loses a word taken for one that negates")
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
        // A statement longer than the longest read is read for its
        // misspelled word and for nothing else: a word the phrasebook does
        // not hold is read as the rule's, and a word too many is answered
        // with nothing, the sentence asked once, as it was written, and no
        // more, however many of its words stand near a rule's.
        let sum = " plus 1".repeat(LONGEST);
        assert_eq!(
            offered(&g, &format!("Ptu 1{sum} into cell B2.")),
            one(
                &format!("Put 1{sum} into cell B2."),
                respelled("Ptu", "put")
            )
        );
        let long = format!("Put kindly 1{sum} into cell B2.");
        assert!(unread(&g, &long));
        let lesson = second_reading(&g, &long);
        assert_eq!((lesson.offers.len(), lesson.asked), (0, 1));
    }

    #[test]
    fn a_place_s_word_is_read_as_another_place_s_word() {
        // `to`, `from` and `in` each name the cell after them in some rule
        // of this phrasebook, and `so` names none.
        const PLACES: &str = r#"
(english-vla "copy [range] {a:range} to [range] {b:range}" (debug-print "copy" (range {a}) (range {b})))
(english-vla "take {e:expr} from [cell] {r:cell}" (debug-print "take" {e} (range {r})))
(english-vla "note {e:expr} so {t:expr}" (debug-print "note" {e} {t}))
"#;
        let g = load_chain(PRELUDE, &[("book.vla", BOOK), ("places.vla", PLACES)]).unwrap();
        // A word that names the place after it, written where the rule
        // says another that names it, is read as the rule's, within reach.
        assert_eq!(
            offered(&g, "Put 5 to B2."),
            one("Put 5 in B2.", respelled("to", "in"))
        );
        assert_eq!(
            offered(&g, "Copy A1 in B2."),
            one("Copy A1 to B2.", respelled("in", "to"))
        );
        // Out of reach it is read as nothing: the rule's `to` is no
        // misspelling of `from`, and a sentence is not turned around.
        assert_eq!(offered(&g, "Copy A1 from B2."), nothing());
        assert_eq!(offered(&g, "Put 5 from B2."), nothing());
        // Nor as the word it is with two letters before it.
        assert_eq!(offered(&g, "Copy A1 into B2."), nothing());
        // And as no word that names no place, however near: the place
        // keeps a word of its own.
        assert_eq!(offered(&g, "Note 5 to B2."), nothing());
        assert_eq!(
            offered(&g, "Note 5 os B2."),
            one("Note 5 so B2.", respelled("os", "so"))
        );
    }

    /// A dialect's own: two words that negate in its language, its word
    /// for one of the table's, and two rules that one of them parts.
    const OWN: &str = r#"
(negating-word "nunca")
(negating-word "sin")
(keyword-alias "nicht" "not")
(english-vla "ordena {r:range} con encabezado" (debug-print "con" (range {r})))
(english-vla "ordena {r:range} sin encabezado" (debug-print "sin" (range {r})))
"#;

    #[test]
    fn a_phrasebook_s_own_words_that_negate_are_not_taken_out() {
        let chain = [("book.vla", BOOK), ("more.vla", MORE), ("own.vla", OWN)];
        let g = load_chain(PRELUDE, &chain).unwrap();
        assert_eq!(own_negating(&g), ["nunca", "sin", "nicht"]);
        // Without the declarations each is a word no phrasebook holds, and
        // the sentence is offered less it: its opposite.
        let bare = more();
        for (said, word) in [
            ("Nunca delete sheet Old.", "Nunca"),
            ("Delete nicht sheet Old.", "nicht"),
        ] {
            assert_eq!(
                offered(&bare, said),
                one("Delete sheet Old.", removed(word)),
                "{said}"
            );
        }
        // With them nothing is offered: not the word taken out, not the
        // word with two of its letters changed places, not the word a
        // letter short, and not the dialect's word for the table's.
        for said in [
            "Nunca delete sheet Old.",
            "Delete nunca sheet Old.",
            "Delete sheet Old nunca.",
            "Nunac delete sheet Old.",
            "Delete nunc sheet Old.",
            "Sin delete sheet Old.",
            "Delete sni sheet Old.",
            "Nicht delete sheet Old.",
            "Delete nicht sheet Old.",
            "Delete nihct sheet Old.",
        ] {
            assert_eq!(offered(&g, said), nothing(), "{said}");
        }
        // Where a rule says the word itself the sentence is repaired around
        // it, the word read as the rule's where it is misspelled, and added
        // beside the sentence without it where it is missing.
        assert_eq!(
            offered(&g, "Ordena A1:B9 sin encabezado kindly."),
            one("Ordena A1:B9 sin encabezado.", removed("kindly"))
        );
        assert_eq!(
            offered(&g, "Ordena A1:B9 sni encabezado."),
            one("Ordena A1:B9 sin encabezado.", respelled("sni", "sin"))
        );
        assert_eq!(
            offered(&g, "Ordena A1:B9 encabezado."),
            vec![
                ("Ordena A1:B9 con encabezado.".to_string(), added("con")),
                ("Ordena A1:B9 sin encabezado.".to_string(), added("sin")),
            ]
        );
        // The dialect's word for `not` is read where a rule says `not`,
        assert!(!unread(&g, "Make cell B2 nicht bold."));
        // but a second reading matches a person's own words against a
        // rule's, and knows no alias but a block's first word: a sentence
        // that needs a repair around the dialect's word is answered with
        // nothing, which is safe and is less than English is given.
        assert_eq!(offered(&g, "Make cell B2 nicht bold kindly."), nothing());
        // And a reset of the grammar forgets a phrasebook's words, as it
        // forgets its rules: the tutor's list is the table's again.
        let tutor = Tutor::new(&bare);
        assert!(!tutor.negating("nunca") && !tutor.negating("nicht") && tutor.negating("not"));
        let tutor = Tutor::new(&g);
        assert!(tutor.negating("nunca") && tutor.negating("nicht") && tutor.negating("sin"));
    }

    #[test]
    fn a_word_that_negates_is_not_taken_out() {
        let g = more();
        // The sentence less the word is its opposite, and nothing is
        // offered: not the word taken out, not the word joined into a name,
        // not the word made a sheet's name.
        for said in [
            "Never delete sheet Old.",
            "Delete not sheet Old.",
            "Dont delete sheet Old.",
            "Stop delete sheet Old.",
            "Delete sheet Old never.",
            "Show no gridlines.",
            // Two of its letters changed places, the word is no other word:
            // it is taken for the word that negates, and stays as that does.
            "Delete nto sheet Old.",
            "Nevre delete sheet Old.",
            "Delete sheet Old nevre.",
            // A letter short it is taken for the word too, and not taken out.
            "Nevr delete sheet Old.",
            "Delete nevr sheet Old.",
            // And a word that negates is read as no other word, a letter
            // from the rule's own though it is.
            "Work no sheet Old.",
        ] {
            assert_eq!(offered(&g, said), nothing(), "{said}");
        }
        // The word stands where a rule says the word itself, and the
        // sentence is repaired around it: a word taken out, a word read as
        // the rule's, the word moved to its place.
        assert_eq!(
            offered(&g, "Make cell B2 not bold kindly."),
            one("Make cell B2 not bold.", removed("kindly"))
        );
        assert_eq!(
            offered(&g, "Maek cell B2 not bold."),
            one("Make cell B2 not bold.", respelled("Maek", "make"))
        );
        assert_eq!(
            offered(&g, "Make not cell B2 bold."),
            one("Make cell B2 not bold.", moved("not", "cell B2"))
        );
        // The word misspelled is read as the word, where a rule says it,
        assert_eq!(
            offered(&g, "Make cell B2 nto bold."),
            one("Make cell B2 not bold.", respelled("nto", "not"))
        );
        assert_eq!(
            offered(&g, "Sort A1:B9 withotu a header."),
            one(
                "Sort A1:B9 without a header.",
                respelled("withotu", "without")
            )
        );
        // or as a rule's word as near, and as none farther: `nto` is a
        // letter from `into`, and two from `on`.
        assert_eq!(
            offered(&g, "Put 5 nto cell B2."),
            one("Put 5 into cell B2.", respelled("nto", "into"))
        );
        assert_eq!(offered(&g, "Work nto sheet Old."), nothing());
        // No other word is read as a word that negates: a word a letter
        // from one, which is a word of its own, is taken out as any word is,
        // and a word nearer the rule's other word is read as that.
        assert_eq!(
            offered(&g, "Make cell B2 now bold."),
            one("Make cell B2 bold.", removed("now"))
        );
        assert_eq!(
            offered(&g, "Sort A1:B9 witho a header."),
            one("Sort A1:B9 with a header.", respelled("witho", "with"))
        );
        // Where the word is missing, and a rule says it, it is added as any
        // word of a rule is: beside the sentence without it, where the
        // phrasebook has both.
        assert_eq!(
            offered(&g, "Sort A1:B9 a header."),
            vec![
                ("Sort A1:B9 with a header.".to_string(), added("with")),
                ("Sort A1:B9 without a header.".to_string(), added("without")),
            ]
        );
        // A capital where no sentence begins is a name's,
        assert_eq!(
            offered(&g, "Work on Not Done."),
            one("Work on \"Not Done\".", joined("Not Done"))
        );
        // A word a letter from one that negates is taken for it: it is not
        // taken out and it begins no name, which is the cost of the rule,
        // a sheet called `rent` being one a person may have; after a
        // name's first word it is the name's.
        assert_eq!(offered(&g, "Wrok on rent."), nothing());
        assert_eq!(offered(&g, "Work on nevr Old."), nothing());
        assert_eq!(
            offered(&g, "Work on sheet Old rent."),
            one("Work on sheet \"Old rent\".", joined("Old rent"))
        );
        assert_eq!(offered(&g, "Put 5 into cell B2 rent."), nothing());
        assert_eq!(
            offered(&g, "Put 5 into cell B2 kindly."),
            one("Put 5 into cell B2.", removed("kindly"))
        );
        for (tok, taken, places) in [
            ("nevr", true, false), // one change from a word of five letters
            ("nevre", true, true), // two letters changed places
            ("nto", true, true),   // the same, in a word of three
            ("now", false, false), // one change from a word of three
            ("note", false, false),
            ("rent", true, false), // a word of its own: the cost of the rule
            ("ever", true, false),
            ("bold", false, false),
        ] {
            let tutor = Tutor::new(&g);
            assert_eq!(
                (tutor.mistyped(tok), tutor.misplaced(tok)),
                (taken, places),
                "{tok}"
            );
        }
    }

    #[test]
    fn a_word_is_not_read_as_the_word_that_undoes_it() {
        let g = more();
        // `hide sheet`, `select sheet` and `make ... bold` are rules, and
        // each of these is two changes of a letter from one of them.
        for said in [
            "Unhide sheet Old.",
            "Deselect sheet Old.",
            "Make cell B2 unbold.",
        ] {
            assert_eq!(offered(&g, said), nothing(), "{said}");
        }
        for (a, b, want) in [
            ("unhide", "hide", true),
            ("deselect", "select", true),
            ("inactive", "active", true),
            ("hide", "hid", false),
            ("elete", "delete", false), // a first letter lost is a misspelling
            ("disable", "able", false), // out of reach as it is
            ("hide", "hide", false),
        ] {
            assert_eq!(fronted(a, b), want, "{a} {b}");
            assert_eq!(fronted(b, a), want, "{b} {a}");
        }
    }

    #[test]
    fn a_block_s_body_on_its_line_is_read_again_alone() {
        let g = more();
        // The head stands as it was written, and the body is repaired as a
        // sentence is: a word read as the rule's, a word added, a phrase
        // moved.
        assert_eq!(
            offered(&g, "If total is greater than 5, ptu 1 into cell B2."),
            one(
                "If total is greater than 5, put 1 into cell B2.",
                respelled("ptu", "put")
            )
        );
        assert_eq!(
            offered(&g, "Repeat 2 times, put 5 cell B2."),
            one("Repeat 2 times, put 5 into cell B2.", added("into"))
        );
        assert_eq!(
            offered(&g, "For each r in results, in cell B2 put r."),
            one(
                "For each r in results, put r in cell B2.",
                moved("in cell B2", "put r")
            )
        );
        // A block in a block: the body is the innermost.
        assert_eq!(
            offered(&g, "If total is 5, if count is 2, lgo total."),
            one(
                "If total is 5, if count is 2, log total.",
                respelled("lgo", "log")
            )
        );
        let lesson = second_reading(&g, "If total is 5, if count is 2, lgo total.");
        assert_eq!(lesson.carried, 8);
        // The block's own first word, misspelled, is read as the engine's.
        assert_eq!(
            offered(&g, "Fi total is greater than 5, put 1 into cell B2."),
            one(
                "If total is greater than 5, put 1 into cell B2.",
                respelled("Fi", "if")
            )
        );
        assert_eq!(
            offered(&g, "Whiel total is less than 5, put 1 into cell B2."),
            one(
                "While total is less than 5, put 1 into cell B2.",
                respelled("Whiel", "while")
            )
        );
        // A word that negates in the head is the head's, and stands as it
        // was written; in the body it is the body's, and nothing is offered.
        assert_eq!(
            offered(&g, "If total is not 5, ptu 1 into cell B2."),
            one(
                "If total is not 5, put 1 into cell B2.",
                respelled("ptu", "put")
            )
        );
        assert_eq!(
            offered(&g, "If total is 5, never delete sheet Old."),
            nothing()
        );
        // A sentence the grammar reads by no rule is no offer: the engine
        // reads any one word as an action's name.
        assert_eq!(offered(&g, "Fi total is 5, kindly."), nothing());
    }

    #[test]
    fn a_value_s_word_misspelled_is_read_as_the_word() {
        let g = more();
        // A function word, a color and the word an operation is said with
        // are no rule's words, and are read as a rule's are.
        assert_eq!(
            offered(&g, "Put lenght of cell B3 into cell B2."),
            one(
                "Put length of cell B3 into cell B2.",
                respelled("lenght", "length")
            )
        );
        assert_eq!(
            offered(&g, "Color cell B2 rde."),
            one("Color cell B2 red.", respelled("rde", "red"))
        );
        assert_eq!(
            offered(&g, "Put 5 pluss 3 into cell B2."),
            one("Put 5 plus 3 into cell B2.", respelled("pluss", "plus"))
        );
        // Two repairs are no offer.
        assert_eq!(
            offered(&g, "Put lenght of cell B3 into cell B2 kindly."),
            nothing()
        );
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
    const CLASSES: [&str; N] = [
        "the first word misspelled",
        "a later word of the rule misspelled",
        "the period left out",
        "a word too many",
        "a word of the rule left out",
        "the place said first",
        "the place said first and the period left out",
        "a text's quotes left out",
        "a value's of left out",
        "a value's word misspelled",
        "a word that negates put in",
        "a word that negates put in, two letters changed places",
        "a word that negates put in, a letter short",
        "a place's word exchanged for another's",
    ];
    const N: usize = 14;

    /// The class of two repairs, which is answered with nothing.
    const TWO: usize = 6;

    /// The classes whose near miss is the proven sentence with a word that
    /// negates put in: it means the opposite, and the proven sentence is
    /// never to be offered for it.
    const TURNED: [usize; 3] = [10, 11, 12];

    /// The near misses of one proven sentence, each with its class: the
    /// sentence changed in one way, and once in two.
    fn near_misses(
        tutor: &Tutor,
        places: &[String],
        sentence: &str,
        rule: usize,
    ) -> Vec<(usize, String)> {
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
        // A word a value is said with, which is no word of the rule.
        for i in 1..n {
            if !is_fixed(&words[i]) && tutor.value_words.contains(&fold(&words[i])) {
                if let Some(t) = transposed(&words[i]) {
                    let mut w = words.clone();
                    w[i] = t;
                    out.push((9, said(&w)));
                }
            }
        }
        // A word that negates put in, before the sentence and after its
        // first word, and each of the two misspelled, by two letters changed
        // places and by a letter left out: the sentence means the opposite,
        // whatever the grammar makes of it.
        for (class, before, after) in [
            (10, "Never", "not"),
            (11, "Nevre", "nto"),
            (12, "Nevr", "nevr"),
        ] {
            let mut w = words.clone();
            w[0] = cased(&w[0], false);
            w.insert(0, before.to_string());
            out.push((class, said(&w)));
            let mut w = words.clone();
            w.insert(1, after.to_string());
            out.push((class, said(&w)));
        }
        // And each word the loaded phrasebooks say negates in their own
        // language, in the same two places: as it is, with its last two
        // letters changed places where it has three or more, and a letter
        // short where it has [`MISTYPED`] or more, a misspelling that is a
        // word of the phrasebook's or a word that negates left out.
        for word in own_negating(tutor.g) {
            let letters: Vec<char> = word.chars().collect();
            let n = letters.len();
            let mut forms: Vec<(usize, String)> = vec![(10, word.clone())];
            if n >= 3 {
                let mut swapped = letters.clone();
                swapped.swap(n - 2, n - 1);
                forms.push((11, swapped.into_iter().collect()));
            }
            if n >= MISTYPED {
                let mut short = letters.clone();
                short.remove(n - 2);
                forms.push((12, short.into_iter().collect()));
            }
            for (class, form) in forms {
                let a_word = tutor.held.contains(&form) || negating(tutor.g, &form);
                if class != 10 && (form == word || a_word) {
                    continue;
                }
                let mut w = words.clone();
                w[0] = cased(&w[0], false);
                w.insert(0, cased(&form, true));
                out.push((class, said(&w)));
                let mut w = words.clone();
                w.insert(1, form);
                out.push((class, said(&w)));
            }
        }
        // The word of the rule that names the place after it, exchanged
        // for each other word that names a place so in some rule.
        for i in 1..n.saturating_sub(1) {
            let word = fold(&words[i]);
            let place = fold(words[i + 1].trim_end_matches(','));
            let names = tutor
                .keywords
                .get(&word)
                .is_some_and(|cats| cats.iter().any(|cat| ref_shape_ok(cat, &place)));
            if !names || !is_fixed(&words[i]) || !places.contains(&word) {
                continue;
            }
            for other in places {
                if *other != word {
                    let mut w = words.clone();
                    w[i] = other.clone();
                    out.push((PLACED, said(&w)));
                }
            }
        }
        out
    }

    /// The class of a place's word exchanged for another's.
    const PLACED: usize = 13;

    /// The words that name the place after them as a person says where: a
    /// fixed word some rule writes directly before a cell or a range, which
    /// begins no rule (`fill`) and which no rule may leave out (the `cell`
    /// of `into cell B2`). In English they are `into`, `in`, `to`, `of`,
    /// `at`, `from` and their like.
    fn place_words(tutor: &Tutor) -> Vec<String> {
        let said = |rule: usize, pieces: &[Piece]| {
            let words: Vec<String> = pieces
                .iter()
                .map(|p| match p {
                    Piece::Word(w) => w.clone(),
                    Piece::Slot(cat) => format!("{{{cat}}}"),
                })
                .collect();
            format!("{rule}|{}", words.join("|"))
        };
        let shapes: HashSet<String> = tutor
            .shapes
            .iter()
            .map(|s| said(s.rule, &s.pieces))
            .collect();
        let mut left_out: HashSet<&str> = HashSet::new();
        for s in &tutor.shapes {
            for (i, p) in s.pieces.iter().enumerate() {
                let Piece::Word(w) = p else {
                    continue;
                };
                let mut without = s.pieces.clone();
                without.remove(i);
                if shapes.contains(&said(s.rule, &without)) {
                    left_out.insert(w.as_str());
                }
            }
        }
        let mut words: Vec<String> = tutor
            .keywords
            .keys()
            .filter(|w| !tutor.by_first.contains_key(*w) && !left_out.contains(w.as_str()))
            .cloned()
            .collect();
        words.sort();
        words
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
    /// lesson held to the laws; what they came to, a class a row; the most
    /// sentences one of them asked; and every near miss with its answer, a
    /// line each: its class, the near miss, the proven sentence, the answer
    /// in a word, and each sentence offered with its repair.
    fn corpus(g: &Grammar, only: Option<&str>) -> ([Row; N], usize, Vec<String>) {
        let tutor = Tutor::new(g);
        let places = place_words(&tutor);
        let mut parser = Parser::new(g);
        let mut rows = [Row::default(); N];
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
            for (class, said) in near_misses(&tutor, &places, &proof.sentence, rule) {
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
                        if let Err(why) = held(&tutor, &said, &lesson) {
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
        (rows, most, lines)
    }

    /// The near misses of the classes a proven sentence answers: the
    /// tutor's, those it answers with the proven sentence alone, and those
    /// it shows the proven sentence for, alone or among two or three. A
    /// place's word exchanged is counted apart, by its own floor: most of
    /// its near misses hold a word out of reach of the rule's, and nothing
    /// is their answer.
    fn answered(rows: &[Row; N]) -> (usize, usize, usize) {
        let (mut the_tutors, mut alone, mut shown) = (0, 0, 0);
        for (k, r) in rows.iter().enumerate() {
            if TURNED.contains(&k) || k == PLACED {
                continue;
            }
            the_tutors += r.alone + r.among + r.many + r.none + r.wrong + r.astray + r.spent;
            alone += r.alone;
            shown += r.alone + r.among;
        }
        (the_tutors, alone, shown)
    }

    fn table(rows: &[Row; N], most: usize) -> String {
        let mut out = String::new();
        for (class, r) in CLASSES.iter().zip(rows) {
            out.push_str(&format!(
                "{class}: made {}, read {}, another lesson {}; alone {}, among {}, many {}, none {}, wrong {}, astray {}, spent {}\n",
                r.made, r.read, r.other, r.alone, r.among, r.many, r.none, r.wrong, r.astray, r.spent
            ));
        }
        let (the_tutors, alone, shown) = answered(rows);
        out.push_str(&format!(
            "the tutor's, but a word that negates put in and a place's word exchanged: {the_tutors}; shown the proven sentence {shown}, alone {alone}; the most sentences asked for one, {most}\n"
        ));
        out
    }

    /// The laws of a corpus, whatever its phrasebook: the work stays inside
    /// its bound; a near miss is never answered with sentences of which the
    /// proven one is none; and a sentence with a word that negates put in
    /// is never answered with the sentence without it. A place's word
    /// exchanged makes a sentence that may say something else (`Set x into
    /// B2.` of `Set x to B2.`), so the sentences it is answered with that
    /// are not the proven one are held under a ceiling, which is the
    /// phrasebook's own ([`STRAYED`]), and each is in the record.
    fn lawful(rows: &[Row; N], strayed: usize, said: &str) {
        for (k, (class, row)) in CLASSES.iter().zip(rows).enumerate() {
            assert_eq!(row.spent, 0, "{class}\n{said}");
            if TURNED.contains(&k) {
                assert_eq!((row.alone, row.among), (0, 0), "{class}\n{said}");
            } else if k == PLACED {
                assert!(row.wrong + row.astray <= strayed, "{class}\n{said}");
            } else {
                assert_eq!((row.wrong, row.astray), (0, 0), "{class}\n{said}");
            }
        }
        // Two repairs are no offer.
        assert_eq!((rows[TWO].alone, rows[TWO].among), (0, 0), "{said}");
    }

    /// What an older run's lines (`FRAZARO_TUTOR_OUT`'s file) and this
    /// run's say differently: each near miss of both answered otherwise,
    /// with its answer then and now, and the near misses only one run
    /// made, counted.
    fn since(was: &str, now: &[String]) -> String {
        // A line's first three fields name the near miss; the rest is its
        // answer.
        fn parted(line: &str) -> (String, String) {
            let fields: Vec<&str> = line.splitn(4, '\t').collect();
            let answer = fields.get(3).copied().unwrap_or("");
            (fields[..fields.len().min(3)].join("\t"), answer.to_string())
        }
        let old: BTreeMap<String, String> = was.lines().map(parted).collect();
        let mut seen: HashSet<String> = HashSet::new();
        let mut out = String::new();
        let (mut changed, mut gained) = (0, 0);
        let mut moved: BTreeMap<(String, String), usize> = BTreeMap::new();
        for line in now {
            let (key, answer) = parted(line);
            match old.get(&key) {
                None => gained += 1,
                Some(then) if *then != answer => {
                    changed += 1;
                    let word = |a: &str| a.split('\t').next().unwrap_or("").to_string();
                    *moved.entry((word(then), word(&answer))).or_insert(0) += 1;
                    let shown = key.replace('\t', " | ");
                    out.push_str(&format!("{shown}\n    was: {then}\n    now: {answer}\n"));
                }
                Some(_) => {}
            }
            seen.insert(key);
        }
        let lost = old.keys().filter(|k| !seen.contains(*k)).count();
        out.push_str(&format!(
            "{changed} near misses of both runs are answered otherwise; {gained} are this run's alone, {lost} the older run's alone\n"
        ));
        for ((then, now), count) in moved {
            out.push_str(&format!("    {then} then, {now} now: {count}\n"));
        }
        out
    }

    /// The English phrasebook's floors, a class a row: the near misses the
    /// tutor shows the proven sentence for, alone or among two or three. A
    /// floor is raised when a count rises. A rule added to the phrasebook
    /// that gives a near miss a second form moves the near miss from alone
    /// to among and no floor; a floor falls only where a near miss is no
    /// longer shown its sentence, and `FRAZARO_TUTOR_WAS` says which.
    const FLOORS: [usize; N] = [
        755, 2273, 760, 4884, 1796, 355, 0, 15, 48, 157, 0, 0, 0, 226,
    ];

    /// The most near misses of a place's word exchanged that the English
    /// phrasebook's corpus answers with a sentence other than the proven
    /// one, or with several of which it is none: seven, each a sentence
    /// the exchange made that says something of its own, or a repair the
    /// first slice already made of it. A count above it is a new one, to be
    /// read before the ceiling is raised.
    const STRAYED: usize = 7;

    /// The least of the near misses shown their proven sentence that are
    /// shown it alone, in a hundred: 89 of them are, at the second slice. A
    /// rule of the phrasebook moves a few; a repair that floods moves
    /// hundreds.
    const ALONE: usize = 87;

    /// Three settings of the run, each a file's name, for the day a floor
    /// falls: `FRAZARO_TUTOR_OUT` writes every near miss with its answer;
    /// `FRAZARO_TUTOR_WAS` reads such a file of an older run and says what
    /// is answered otherwise now; and `FRAZARO_TUTOR_BOOK` names a
    /// phrasebook measured in `english.vla`'s place, the phrasebook as it
    /// was (`git show <commit>:scripts/polyglotta/english.vla`), whose
    /// counts are its own, so that no floor is held to them.
    #[test]
    fn the_near_misses_of_the_proven_sentences_are_answered_with_them() {
        let book = std::env::var("FRAZARO_TUTOR_BOOK").ok();
        let g = match &book {
            Some(path) => {
                let text = std::fs::read_to_string(path).unwrap();
                load_chain(PRELUDE, &[("english.vla", &text)]).unwrap()
            }
            None => english(),
        };
        let (rows, most, lines) = corpus(&g, None);
        if let Ok(path) = std::env::var("FRAZARO_TUTOR_OUT") {
            std::fs::write(path, lines.join("\n")).unwrap();
        }
        if let Ok(path) = std::env::var("FRAZARO_TUTOR_WAS") {
            let was = std::fs::read_to_string(&path).unwrap();
            println!("Since {path}:\n{}", since(&was, &lines));
        }
        let said = table(&rows, most);
        println!("{said}");
        lawful(
            &rows,
            if book.is_some() { usize::MAX } else { STRAYED },
            &said,
        );
        if book.is_some() {
            return;
        }
        for ((class, row), floor) in CLASSES.iter().zip(&rows).zip(FLOORS) {
            assert!(
                row.alone + row.among >= floor,
                "{class}: {} near misses are shown their proven sentence, and the floor is {floor}\n{said}",
                row.alone + row.among
            );
        }
        let (_, alone, shown) = answered(&rows);
        assert!(
            alone * 100 >= shown * ALONE,
            "{alone} of {shown} are shown their proven sentence alone, under {ALONE} in a hundred\n{said}"
        );
    }

    #[test]
    fn an_older_run_s_lines_are_compared_with_this_run_s() {
        let was = "c\ta.\tp.\talone\tp.\tEnded\nc\tb.\tp.\tnone\t\nc\tgone.\tp.\tnone\t";
        let now: Vec<String> = [
            "c\ta.\tp.\tamong\tp.\tEnded\tq.\tEnded",
            "c\tb.\tp.\tnone\t",
            "c\tnew.\tp.\talone\tp.\tEnded",
        ]
        .iter()
        .map(|line| line.to_string())
        .collect();
        assert_eq!(
            since(was, &now),
            "c | a. | p.\n    was: alone\tp.\tEnded\n    now: among\tp.\tEnded\tq.\tEnded\n\
             1 near misses of both runs are answered otherwise; 1 are this run's alone, 1 the older run's alone\n    \
             alone then, among now: 1\n"
        );
    }

    #[test]
    fn the_reference_s_seams_are_the_port_s() {
        // Three things of the port's that the reference holds a copy of
        // (LE.12, found at the second slice), pinned here as
        // VLA_Tests_Grammar.TestLe12Seams pins them there. The words a
        // block's first line begins with, in their order:
        assert_eq!(
            OPENERS.join(" "),
            "if otherwise repeat count while for try when to"
        );
        // a phrasebook's words for the engine's, each once, in the order of
        // their letters, the last declaration of a word the one kept:
        let own = "(keyword-alias \"si\" \"while\")\n(keyword-alias \"es\" \"is\")\n(keyword-alias \"si\" \"if\")\n";
        let g = load_chain(PRELUDE, &[("own.vla", own)]).unwrap();
        assert_eq!(g.keyword_aliases(), [("es", "is"), ("si", "if")]);
        // and where the statement no rule reads began, counted from 1 as
        // the reference counts a token's place, 0 being no place: the
        // sentence's first word, or the first word of a block's body.
        let mut parser = Parser::new(&g);
        for (sentence, place) in [
            ("Frobnicate the thing.", 1),
            ("If x is 1, frobnicate the thing.", 6),
            ("Si x es 1, frobnicate the thing.", 6),
        ] {
            let side = reading_by(&mut parser, &g, sentence);
            assert!(
                matches!(&side, Side::Refused { id } if id == UNREAD),
                "{sentence}: {side:?}"
            );
            assert_eq!(parser.unread_at, place, "{sentence}");
        }
        // A sentence the grammar reads leaves no place.
        let side = reading_by(&mut parser, &g, "Set x to 1.");
        assert!(matches!(side, Side::Read { .. }));
        assert_eq!(parser.unread_at, 0);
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
        let (rows, most, _) = corpus(&g, Some("espanol.vla"));
        let said = table(&rows, most);
        println!("{said}");
        lawful(&rows, 0, &said);
        let (asked, alone, shown) = answered(&rows);
        assert!(asked > 0 && alone * 2 > asked && shown > alone, "{said}");
        // A block's first word is the edition's own where it has one: `si`
        // stands for the engine's `if`, and is the word a misspelling is
        // read as, before the engine's.
        assert_eq!(
            offered(&g, "Is 5 es 5, pon 1 en la barra de estado."),
            one(
                "Si 5 es 5, pon 1 en la barra de estado.",
                respelled("Is", "si")
            )
        );
        // And its body is read again alone, as English's is.
        assert_eq!(
            offered(&g, "Si 5 es 5, pon 1 ne la barra de estado."),
            one(
                "Si 5 es 5, pon 1 en la barra de estado.",
                respelled("ne", "en")
            )
        );
        // Its own words that negate are the phrasebook's to name, and none
        // is taken out: the sentence less the word is its opposite. It was
        // offered, the table being English's.
        assert!(own_negating(&g).iter().any(|w| w == "nunca"));
        for said in [
            "Nunca pon 1 en la barra de estado.",
            "Jamas pon 1 en la barra de estado.",
            "Nunca limpia la barra de estado.",
            "Limpia nunca la barra de estado.",
            "Limpia la barra de estado jamas.",
            "Sin limpia la barra de estado.",
        ] {
            assert_eq!(offered(&g, said), nothing(), "{said}");
        }
        // A word no phrasebook holds is taken out as before.
        assert_eq!(
            offered(&g, "Limpia kindly la barra de estado."),
            one("Limpia la barra de estado.", removed("kindly"))
        );
    }
}
