//! The relations as printed (PORT.8, slice 8a): the spelling is the
//! language's since PORT.12 (`vla_lang::rows`), re-exported here so that
//! `reflect::print::line`, `datum`, `target`, `quoted` and the `Printer`
//! sink are what they were for the reader, the door and the view.

pub use vla_lang::rows::{datum, line, quoted, record_line, target, Printer};

use crate::sheet::xml::is_escape_spelling;

/// A row as one line of a terminal, whatever a text in it holds (PORT.19): a
/// control character, a line's or a paragraph's separator and a character
/// that turns the line's direction are each spelled as a workbook's own file
/// spells a character it cannot hold, `_x001B_`, and a text that holds that
/// spelling keeps it apart as the file does, `_x005F_x001B_`. A tab stays,
/// as it does in the file. For a person's eyes and git's lines; a program
/// that reads the rows back takes them as [`line`] prints them.
pub fn one_line(row: &str) -> String {
    if !row.contains(|c: char| c == '_' || spelled(c)) {
        return row.to_string();
    }
    let chars: Vec<char> = row.chars().collect();
    let mut out = String::with_capacity(row.len() + 8);
    for (i, &c) in chars.iter().enumerate() {
        if spelled(c) {
            out.push_str(&format!("_x{:04X}_", c as u32));
        } else if c == '_' && is_escape_spelling(&chars[i..]) {
            out.push_str("_x005F_");
        } else {
            out.push(c);
        }
    }
    out
}

fn spelled(c: char) -> bool {
    (c.is_control() && c != '\t')
        || matches!(c, '\u{2028}' | '\u{2029}' | '\u{202A}'..='\u{202E}' | '\u{2066}'..='\u{2069}')
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_row_is_one_line_and_moves_no_terminal() {
        let row = line(&super::super::Row::Cell {
            sheet: "S",
            addr: "A1",
            value: &super::super::Value::Text("\u{1b}[31mred\u{7}\nnext\u{202e}txt\u{9b}".into()),
        });
        let said = one_line(&row);
        assert_eq!(
            said,
            "(cell \"S\" \"A1\" \"_x001B_[31mred_x0007__x000A_next_x202E_txt_x009B_\")"
        );
        assert_eq!(said.lines().count(), 1);
        // A text that holds the spelling is told from the character.
        assert_eq!(one_line("\"_x001B_\""), "\"_x005F_x001B_\"");
        // Everything else is what it was: a tab, a name, another alphabet.
        for same in [
            "(name \"tax_rate\" \"1\")",
            "a\tb",
            "\"caf\u{e9} \u{5d0} \u{65e5}\"",
        ] {
            assert_eq!(one_line(same), same);
        }
    }
}
