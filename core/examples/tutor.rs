//! The second reading at a command line (LE.12's first slices): a sentence,
//! what the grammar says of it, and the sentences the tutor would offer for
//! it. An instrument, kept out of the package, as `recalc.rs` is; the refusal
//! a person meets in Excel or at the door says none of this yet.
//!
//! ```text
//! cargo run -p frazaro-core --example tutor -- "In cell B2, put 5."
//! cargo run -p frazaro-core --example tutor -- --file sentences.txt
//! cargo run -p frazaro-core --example tutor -- --phrasebook mine.vla "Tally column B."
//! ```
//!
//! Each argument is a sentence; `--file` names a text of sentences, a line
//! each. With no `--phrasebook` the English phrasebook of the repository is
//! loaded; with one or more, that chain, in the order given, over the
//! prelude. Nothing is written and nothing is run.

use std::path::{Path, PathBuf};
use std::process::ExitCode;

use frazaro_core::english::readings::{load_chain, reading, Side};
use frazaro_core::english::tutor::{Lesson, Reading, Repair, Tutor};

fn main() -> ExitCode {
    let root: PathBuf = Path::new(env!("CARGO_MANIFEST_DIR"))
        .parent()
        .map(Path::to_path_buf)
        .unwrap_or_default();
    let mut books: Vec<PathBuf> = Vec::new();
    let mut sentences: Vec<String> = Vec::new();
    let mut args = std::env::args().skip(1);
    while let Some(arg) = args.next() {
        match arg.as_str() {
            "--phrasebook" | "--file" => {
                let Some(path) = args.next() else {
                    eprintln!("{arg} needs a file's name after it.");
                    return ExitCode::from(2);
                };
                if arg == "--phrasebook" {
                    books.push(PathBuf::from(path));
                    continue;
                }
                match std::fs::read_to_string(&path) {
                    Ok(text) => sentences.extend(
                        text.lines()
                            .map(str::trim)
                            .filter(|line| !line.is_empty())
                            .map(str::to_string),
                    ),
                    Err(e) => {
                        eprintln!("{path} could not be read: {e}");
                        return ExitCode::from(2);
                    }
                }
            }
            _ => sentences.push(arg),
        }
    }
    if sentences.is_empty() {
        eprintln!("Give a sentence in quotes, or --file and a text of sentences, a line each.");
        return ExitCode::from(2);
    }
    if books.is_empty() {
        books.push(root.join("scripts/polyglotta/english.vla"));
    }
    let read = |path: &Path| {
        std::fs::read_to_string(path)
            .map_err(|e| format!("{} could not be read: {e}", path.display()))
    };
    let prelude = match read(&root.join("scripts/prelude.vla")) {
        Ok(text) => text,
        Err(e) => {
            eprintln!("{e}");
            return ExitCode::from(2);
        }
    };
    let mut texts: Vec<(String, String)> = Vec::new();
    for book in &books {
        match read(book) {
            Ok(text) => texts.push((
                book.file_name()
                    .map(|n| n.to_string_lossy().into_owned())
                    .unwrap_or_default(),
                text,
            )),
            Err(e) => {
                eprintln!("{e}");
                return ExitCode::from(2);
            }
        }
    }
    let chain: Vec<(&str, &str)> = texts
        .iter()
        .map(|(name, text)| (name.as_str(), text.as_str()))
        .collect();
    let g = match load_chain(&prelude, &chain) {
        Ok(g) => g,
        Err(refusal) => {
            eprintln!("The phrasebook did not load: {}", refusal.id);
            return ExitCode::from(2);
        }
    };
    let tutor = Tutor::new(&g);
    for sentence in &sentences {
        println!("{sentence}");
        match reading(&g, sentence) {
            Side::Read { rule, .. } => match rule {
                Some(pattern) => println!("    The grammar reads it, by the rule '{pattern}'."),
                None => println!("    The grammar reads it, by a form of the engine's own."),
            },
            Side::Refused { id } if id != "english-parse-error" => {
                println!("    The grammar refuses it with a lesson of its own ({id}), so it is not read a second time.");
            }
            Side::Refused { .. } => said(&tutor.second_reading(sentence)),
        }
        println!();
    }
    ExitCode::SUCCESS
}

/// What a second reading found, in an instrument's words: the product's
/// are the message catalogue's to write.
fn said(lesson: &Lesson) {
    println!("    The grammar refuses it as no sentence it knows.");
    let words: Vec<String> = lesson
        .words
        .iter()
        .map(|w| format!("{} ({})", w.text, kind(w.reading)))
        .collect();
    if !words.is_empty() {
        println!("    Read as: {}", words.join(", "));
    }
    if lesson.carried > 0 {
        let head: Vec<&str> = lesson.words[..lesson.carried]
            .iter()
            .map(|w| w.text.as_str())
            .collect();
        println!(
            "    Read a second time after the words a block's first line holds: {}",
            head.join(" ")
        );
    }
    if lesson.spent {
        println!("    Offered: nothing. The budget of sentences to ask ran out.");
    } else if lesson.left > 0 {
        println!(
            "    Offered: nothing. {} sentences of different meanings would work, which is more than is shown.",
            lesson.left
        );
    } else if lesson.offers.is_empty() {
        println!("    Offered: nothing. No one repair makes it a sentence.");
    } else {
        for offer in &lesson.offers {
            println!("    Offered: {}", offer.sentence);
            println!("             {}", repair(&offer.repair));
        }
    }
    println!("    Sentences asked of the grammar: {}", lesson.asked);
}

fn kind(reading: Reading) -> &'static str {
    match reading {
        Reading::Number => "a number",
        Reading::Text => "a text",
        Reading::Cell => "a cell",
        Reading::Range => "a range",
        Reading::Color => "a color",
        Reading::Name => "a name",
        Reading::Held => "a word of the phrasebook",
        Reading::Unheld => "no word of the phrasebook",
        Reading::Whole => "kept whole",
    }
}

fn repair(repair: &Repair) -> String {
    match repair {
        Repair::Ended => "The sentence was given its period.".to_string(),
        Repair::Moved { phrase, past } if !phrase.contains(' ') => {
            format!("The word '{phrase}' was moved to stand after '{past}'.")
        }
        Repair::Moved { phrase, past } => {
            format!("The words '{phrase}' were moved to stand after '{past}'.")
        }
        Repair::Added { word } => format!("The word '{word}' was added."),
        Repair::Removed { word } => format!("The word '{word}' was taken out."),
        Repair::Respelled { wrote, read } => format!("The word '{wrote}' was read as '{read}'."),
        Repair::Joined { words } => {
            format!("The words '{words}' were read as one text and put in quotes.")
        }
    }
}
