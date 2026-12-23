//! The language's laws, held over generated programs (VLA.1). Each law was
//! pinned before on a few fixed inputs (the corpus, five view goldens, one
//! grid); here a seeded generator writes the inputs, the same ones on every
//! run, so that each law is held over programs no one wrote by hand, through
//! the public API an outside user has. A failing case names its seed and
//! prints its input.
//!
//! 1. Reading what the printer wrote gives the same forms, and printing
//!    them again gives the same text.
//! 2. Expansion reaches its fixpoint in one pass: expanding what it wrote
//!    fires no macro and changes nothing.
//! 3. Loading a grid's view and viewing it again gives the same view,
//!    before a frame and after each one, over grids whose formats hold
//!    codes among them, whose `text` rows the load skips (KERNEL.47), and
//!    what they say of a font, an alignment and a border (KERNEL.50), and
//!    formats of groups alone (KERNEL.58).
//! 4. A frame stepped in slices of any budget is the frame stepped whole.
//! 5. A save resumed and stepped once is the original stepped once more.
//! 6. Two machines given the same rows show the same grid and the same
//!    plane, byte for byte, frame after frame, which a hash order leaking
//!    into a frame would break.
//! 7. A grid written between frames is planned as a load of the grid it
//!    leaves plans it: the census after a write and a frame is the census of
//!    a machine made from the same grid (KERNEL.34).
//! 8. A grid's frames are the same however its formulas are written, one
//!    fill each, one fill a row, one fill a column or a formula a cell: the
//!    record cell for cell, frame after frame, the values where a formula a
//!    cell is written with a text of its own; a grid written by rows past
//!    sixteen of them is one whose readers the machine indexes (KERNEL.35).
//! 9. A window's values are its grid record less its formula rows, every
//!    sheet's, twins included, before a frame, after each and after each
//!    write between frames; and a record's window and extent, as the machine
//!    keeps them, are the sheet's walked (KERNEL.37), with the cells keeping a
//!    format alone beside the walk, which a workbook holds no cell for
//!    (KERNEL.46). Its grids' formats hold codes and looks map values to
//!    them, so each record's `text` rows are held too (KERNEL.47).
//!
//! The writes between frames, of laws 7, 9, 11, 12 and 14 and of the grids
//! loaded from their fills, empty a rectangle now and then, value and formula
//! alike (KERNEL.46), so that every law over them holds a cell emptied.
//! 10. Each twin after a frame is its sheet's values as the frame left
//!     them, however many of its cells the frame changed: the twin's record
//!     holds the sheet's value cells and its formulas' values as cells, and
//!     the plane the machine keeps is a fresh load's, over generated grids
//!     most of whose cells change at every frame, with writes between
//!     frames (KERNEL.36).
//! 11. A window's values at the frame before the last complete one, patched
//!     by its changes, are its values now, byte for byte, the changes
//!     naming no cell exactly when the two are equal, or the changes answer
//!     whole: every sheet's and twin's, whole and through windows, right
//!     after a frame, after the writes before the next and while it yields,
//!     over the grids of laws 9, 10 and 8, and grids whose values turn
//!     between ones their records spell alike (KERNEL.42); a cell's `text`
//!     row among its rows (KERNEL.47).
//! 12. A frame's count is the formula cells whose values it changed to the
//!     bit, read before its first step and after its last, each sheet's
//!     count is its share, and the counts during a yield are the last
//!     frame's, stepped whole and in slices; and a frame that changed
//!     nothing, with no write before it, is a fixed point: the next frame
//!     with none before it either changes nothing and leaves every value as
//!     it was (KERNEL.48).
//! 13. Far-apart cells of one text compute what the same cells compute each
//!     written with a text of its own, frame for frame through value writes:
//!     a few texts each copied to scattered cells, one shape however far
//!     apart its cells stand, which the machine cuts into pieces, held to
//!     shapes never cut (KERNEL.54).
//! 14. A frame after a write that changes a formula computes what a whole
//!     frame computes, at every cell: its twin asking every frame whole, and
//!     `Calc` over the grid as the frame began, twins as sheets, where no twin
//!     holds a reason, which `Calc` reading a twin as a sheet would not see; the
//!     readers of the formulas' texts and kinds among them, stepped in slices of
//!     any budget (KERNEL.69).
//! 15. A row's word keeps its formula's kind: the grid's view and its fills load
//!     as a grid of the same kinds, a save resumed and stepped once is the grid
//!     stepped once more, and at every cell the machine computes what `Calc`
//!     computes over the grid it lends (KERNEL.70).
//! 16. A text's forms made one at a time are its forms made all at once, on the
//!     same lines, and refused by the same words; and a board loaded from its
//!     fills, or from the rows a save printed before them, views as the board,
//!     prints the fills again, and stepped once is the board stepped once more:
//!     over boards wider than a value's run and sheets taller than a stretch, of
//!     numbers, texts, errors, formats and sentences (KERNEL.72).
//! 17. A function's call computes one value wherever it stands: at the top,
//!     where the walk meets it, in a template, in a primitive's argument and
//!     handed in by a macro's parameter, over generated functions of the
//!     expand-time arithmetic and generated arguments; two sibling calls write
//!     their own rows in either order; and a source expanded twice writes the
//!     same bytes (VLA.8, LISTOPS-CONFLUENCE).
//! 18. A grid of spills saved at rest loads as it was: its view and its fills
//!     each load as a grid whose view is the view and whose fills are the
//!     fills, a spill's `spill` row and the values it laid among them, and
//!     each, resumed and written as the grid is, stepped once is the grid
//!     stepped once more, frame after frame, over grids whose spills grow,
//!     shrink, give way to one value, are blocked and are written away, a
//!     formula reading each through `#`, by an address and through the twin;
//!     and law 11 holds over them, a spill's cells and its anchor named by the
//!     changes where it moves (KERNEL.55).
//! 19. A grid whose formulas read cells by defined names computes what the
//!     same grid computes with each address written out, value for value at
//!     every frame, through writes of values, of formulas and of the names
//!     themselves, a name written again placing its readers under the text
//!     it then holds; and where every name is cells every `$` holds, the
//!     grid is planned as its addresses are, its census theirs but for the
//!     texts and no shape every frame's for a name (KERNEL.78).

use std::collections::{BTreeMap, BTreeSet};

use vla_lang::calc::graph::is_formula;
use vla_lang::calc::library;
use vla_lang::calc::{Calc, CellId, Values};
use vla_lang::expand::expand_text;
use vla_lang::form::Form;
use vla_lang::machine::{Draft, Machine, Viewed};
use vla_lang::printer::write_datum;
use vla_lang::reader::{each_form, read_forms};
use vla_lang::refers::shift_a1_references;
use vla_lang::rows::quoted;
use vla_lang::sheet::{column_letters, parse_a1_range, A1Range};
use vla_lang::view::{view_text, window_of};

const PRELUDE: &str = include_str!("../testdata/prelude.vla");
const GOLDEN: &str = include_str!("../testdata/instructions_golden.vla");

/// splitmix64, the generator's whole randomness: seeded, so every run
/// writes the same programs.
struct Rng(u64);

impl Rng {
    fn new(seed: u64) -> Rng {
        Rng(seed)
    }

    fn next(&mut self) -> u64 {
        self.0 = self.0.wrapping_add(0x9E37_79B9_7F4A_7C15);
        let mut z = self.0;
        z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
        z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
        z ^ (z >> 31)
    }

    fn below(&mut self, n: usize) -> usize {
        (self.next() % n as u64) as usize
    }

    fn pick<'a, T>(&mut self, xs: &'a [T]) -> &'a T {
        &xs[self.below(xs.len())]
    }
}

// ---- 1. reading and printing ------------------------------------------

/// What a symbol may be made of: anything but a delimiter, `#` never first
/// (`symbol`), since a word never begins with it (VLA.18).
const SYMBOL_CHARS: &[char] = &[
    'a', 'b', 'z', 'A', 'Z', '0', '9', '-', '+', '*', '/', '<', '=', '>', '!', '?', '.', '_', '&',
    '#', '$', '%', ':', '\'', '`', ',', '@', '[', ']', '{', '}', '|', '~', '^', 'é', 'λ',
];

/// What a string may hold, the printer's escapes and the delimiters among it.
const STRING_CHARS: &[char] = &[
    'a', ' ', '"', '\\', '(', ')', ';', '\t', '\n', '\r', 'é', 'λ', '=', '1',
];

fn chars(r: &mut Rng, pool: &[char], most: usize) -> String {
    let n = 1 + r.below(most);
    (0..n).map(|_| *r.pick(pool)).collect()
}

/// A symbol's text, a `#` that would begin it moved inside it (VLA.18).
fn symbol(r: &mut Rng) -> String {
    let s = chars(r, SYMBOL_CHARS, 6);
    if s.starts_with('#') {
        format!("a{s}")
    } else {
        s
    }
}

/// One form's text: a symbol, a string written with the reader's escapes or
/// written raw (VLA.18; its text holds no `#`, so one closes it), or a list
/// of up to three of them, six levels deep at most.
fn form_text(r: &mut Rng, depth: u32) -> String {
    match r.below(if depth >= 5 { 3 } else { 5 }) {
        0 => symbol(r),
        1 => {
            let body = chars(r, STRING_CHARS, 8)
                .replace('\\', "\\\\")
                .replace('"', "\\\"");
            format!("\"{body}\"")
        }
        2 => format!("#\"{}\"#", chars(r, STRING_CHARS, 8)),
        _ => {
            let k = r.below(4);
            let items: Vec<String> = (0..k).map(|_| form_text(r, depth + 1)).collect();
            format!("({})", items.join(" "))
        }
    }
}

#[test]
fn reading_what_the_printer_wrote_gives_the_same_forms() {
    for seed in 1..=3u64 {
        let mut r = Rng::new(seed);
        for case in 0..1000 {
            let src = form_text(&mut r, 0);
            let forms = read_forms(&src)
                .unwrap_or_else(|e| panic!("seed {seed} case {case}: {src:?} refused: {}", e.text));
            let printed: Vec<String> = forms.iter().map(write_datum).collect();
            let again = read_forms(&printed.join("\n")).unwrap_or_else(|e| {
                panic!("seed {seed} case {case}: {printed:?} refused: {}", e.text)
            });
            assert_eq!(again, forms, "seed {seed} case {case}: {src:?}");
            let reprinted: Vec<String> = again.iter().map(write_datum).collect();
            assert_eq!(reprinted, printed, "seed {seed} case {case}: {src:?}");
        }
    }
}

// ---- 2. expansion ------------------------------------------------------

/// The prelude's definitions, its macros and (VLA.8) its functions, the
/// list library: each name, its fixed parameters' count, and whether a rest
/// parameter follows them.
fn prelude_definitions(kind: &str) -> Vec<(String, usize, bool)> {
    let forms = read_forms(PRELUDE).expect("the prelude reads");
    forms
        .iter()
        .filter_map(|f| {
            let Form::List(l) = f else { return None };
            let (Some(Form::Sym(head)), Some(Form::List(sig))) = (l.items.first(), l.items.get(1))
            else {
                return None;
            };
            if head != kind {
                return None;
            }
            let Some(Form::Sym(name)) = sig.items.first() else {
                return None;
            };
            let params = &sig.items[1..];
            let rest = params
                .iter()
                .position(|p| matches!(p, Form::Sym(s) if s == "&"));
            Some((name.clone(), rest.unwrap_or(params.len()), rest.is_some()))
        })
        .collect()
}

/// A call of one of the prelude's definitions, its arguments variables, numbers,
/// quoted lists, core forms, or calls again, three levels deep at most.
fn call(r: &mut Rng, macros: &[(String, usize, bool)], depth: u32) -> String {
    let (name, fixed, rest) = r.pick(macros);
    let extra = if *rest { r.below(3) } else { 0 };
    let args: Vec<String> = (0..fixed + extra)
        .map(|_| argument(r, macros, depth + 1))
        .collect();
    if args.is_empty() {
        format!("({name})")
    } else {
        format!("({name} {})", args.join(" "))
    }
}

fn argument(r: &mut Rng, macros: &[(String, usize, bool)], depth: u32) -> String {
    match r.below(if depth >= 3 { 4 } else { 5 }) {
        0 => format!("x{}", r.below(9)),
        1 => r.below(100).to_string(),
        2 => {
            let items: Vec<String> = (0..r.below(4)).map(|i| format!("q{i}")).collect();
            format!("(quote ({}))", items.join(" "))
        }
        3 => format!("(debug-print x{})", r.below(9)),
        _ => call(r, macros, depth),
    }
}

/// Expanding what an expansion wrote fires nothing and changes nothing.
fn assert_fixpoint(program: &str, what: &str) {
    let (once, _) = expand_text(program, PRELUDE, true)
        .unwrap_or_else(|e| panic!("{what}: refused: {}", e.text));
    let (twice, fired) = expand_text(&once, PRELUDE, true)
        .unwrap_or_else(|e| panic!("{what}: its expansion refused: {}\n{once}", e.text));
    assert_eq!(
        fired, 0,
        "{what}: a second pass fired {fired} macro(s)\n{program}"
    );
    assert_eq!(
        twice, once,
        "{what}: a second pass changed the text\n{program}"
    );
}

#[test]
fn expansion_reaches_its_fixpoint_in_one_pass() {
    assert_fixpoint(GOLDEN, "the corpus golden");
    let mut macros = prelude_definitions("defmacro");
    assert_eq!(macros.len(), 36, "the prelude's macros, read off it");
    let functions = prelude_definitions("defexpand");
    assert_eq!(functions.len(), 9, "the prelude's functions, read off it");
    macros.extend(functions);
    let (mut expanded, mut refused) = (0, 0);
    for seed in 1..=4u64 {
        let mut r = Rng::new(seed);
        for case in 0..30 {
            let program = call(&mut r, &macros, 0);
            if expand_text(&program, PRELUDE, true).is_err() {
                // A call whose arguments a macro cannot take (a number where
                // a quoted list belongs) is refused by name; the law speaks
                // of what expands.
                refused += 1;
                continue;
            }
            expanded += 1;
            assert_fixpoint(&program, &format!("seed {seed} case {case}"));
        }
    }
    assert!(
        expanded >= 60,
        "{expanded} programs expanded and {refused} were refused: too few to hold the law over"
    );
}

// ---- 3 to 6. the machine -----------------------------------------------

const SHEET: &str = "G";
const COLUMNS: &[&str] = &["A", "B", "C", "D", "E", "F"];
const ROWS: usize = 5;

/// A grid's rows over A1:F5: empty cells, numbers, texts and formulas. A
/// formula reads only the cells before it in reading order this frame, and
/// any cell of the last frame through the twin, so no frame holds a cycle.
fn grid_rows(r: &mut Rng) -> String {
    let all: Vec<String> = (0..ROWS)
        .flat_map(|row| COLUMNS.iter().map(move |c| format!("{c}{}", row + 1)))
        .collect();
    let mut out = format!("(sheet \"{SHEET}\" visible)\n");
    for (i, a) in all.iter().enumerate() {
        match r.below(10) {
            0..=2 => {}
            3 | 4 => {
                let n = r.below(201) as f64 / 2.0;
                out.push_str(&format!("(cell \"{SHEET}\" \"{a}\" {n})\n"));
            }
            5 => {
                let t = r.below(10);
                out.push_str(&format!("(cell \"{SHEET}\" \"{a}\" \"t{t}\")\n"));
            }
            _ => {
                let f = expr(r, &all[..i], &all, i / COLUMNS.len(), 0);
                out.push_str(&format!("(formula \"{SHEET}\" \"{a}\" \"={f}\")\n"));
            }
        }
    }
    out
}

/// A formula over the earlier cells, the last frame's, numbers and the
/// language library's functions, three levels deep at most, the lookups
/// and the criteria among them over the last frame's columns and rows
/// every `$` holds and over the rows above (KERNEL.8). `row` is the
/// formula's row less one, so `A1:F{row}` is every row above it.
fn expr(r: &mut Rng, earlier: &[String], all: &[String], row: usize, depth: u32) -> String {
    if depth >= 3 || r.below(3) == 0 {
        return match r.below(4) {
            0 if !earlier.is_empty() => r.pick(earlier).clone(),
            1 => format!("{SHEET}.last!{}", r.pick(all)),
            _ => r.below(10).to_string(),
        };
    }
    let e = |r: &mut Rng| expr(r, earlier, all, row, depth + 1);
    match r.below(11) {
        0 => format!("{}+{}", e(r), e(r)),
        1 => format!("{}-{}", e(r), e(r)),
        2 => format!("({})*{}", e(r), e(r)),
        3 => format!("{}/{}", e(r), e(r)),
        4 => format!("{}&{}", e(r), e(r)),
        5 => format!("IF({}>{},{},{})", e(r), e(r), e(r), e(r)),
        6 if row > 0 => format!("SUM(A1:F{row})"),
        6 => format!("SUM({},{})", e(r), e(r)),
        7 => format!("MOD({},{})", e(r), e(r)),
        8 => format!("CHOOSE({},{},{})", 1 + r.below(2), e(r), e(r)),
        9 => {
            let c = r.pick(COLUMNS);
            match r.below(9) {
                0 => format!(
                    "MATCH({},{SHEET}.last!${c}$1:${c}${ROWS},{})",
                    e(r),
                    r.pick(&["0", "1", "-1"])
                ),
                1 => {
                    let n = 1 + r.below(ROWS);
                    format!("XMATCH({},{SHEET}.last!$A${n}:$F${n},1)", e(r))
                }
                2 => format!("COUNTIF({SHEET}.last!$A$1:$F${ROWS},{})", e(r)),
                3 if row > 0 => format!("SUMIF(A1:F{row},{},A1:F{row})", e(r)),
                4 => format!(
                    "IFERROR(VLOOKUP({},{SHEET}.last!$A$1:$C${ROWS},2,FALSE),{})",
                    e(r),
                    e(r)
                ),
                // Arrays (KERNEL.8, slice f): an array parameter given an
                // expression, an array function, and `:` between two
                // expressions over the rows above.
                6 => format!(
                    "SUMPRODUCT(({SHEET}.last!${c}$1:${c}${ROWS}>{})*{SHEET}.last!$A$1:$A${ROWS})",
                    e(r)
                ),
                7 => format!(
                    "INDEX(SORT({SHEET}.last!${c}$1:${c}${ROWS},1,{}),{})",
                    r.pick(&["1", "-1"]),
                    1 + r.below(ROWS)
                ),
                8 if row > 0 => format!("SUM(A1:INDEX(A1:F{row},{}))", 1 + r.below(row)),
                _ => format!(
                    "INDEX({SHEET}.last!$A$1:$F${ROWS},{},{})",
                    1 + r.below(ROWS),
                    1 + r.below(6)
                ),
            }
        }
        _ => format!("MAX(ABS({}),INT({}))", e(r), e(r)),
    }
}

fn load(rows: &str, what: &str) -> Machine {
    Machine::load(rows, library::language())
        .unwrap_or_else(|e| panic!("{what}: line {}: {}\n{rows}", e.line, e.refusal.text))
}

/// A machine's save: the grid view of every sheet a program sees.
fn save(m: &Machine) -> String {
    (0..m.sheets())
        .filter_map(|i| m.sheet_name(i))
        .map(|name| match m.view("grid", name, None) {
            Ok(Viewed::Text(t)) => t,
            other => panic!("{other:?}"),
        })
        .collect()
}

fn plane(m: &Machine) -> Vec<u8> {
    match m.view("plane", SHEET, Some("A1:F5")) {
        Ok(Viewed::Bytes(b)) => b,
        other => panic!("{other:?}"),
    }
}

#[test]
fn loading_a_view_and_viewing_it_again_gives_the_same_view() {
    let mut texts = 0;
    let mut groups = 0;
    let mut alone = 0;
    for seed in 1..=50u64 {
        let mut r = Rng::new(seed);
        let rows = grid_rows(&mut r);
        // Every second grid dressed with formats whose codes print `text`
        // rows, which the load skips and the view prints again (KERNEL.47).
        let rows = match seed % 2 {
            0 => dressed(&mut r, &rows),
            _ => rows,
        };
        let mut m = load(&rows, &format!("seed {seed}"));
        for frame in 0..=2 {
            let saved = save(&m);
            let again = load(&saved, &format!("seed {seed}, frame {frame}'s save"));
            assert_eq!(save(&again), saved, "seed {seed}, frame {frame}\n{rows}");
            texts += saved.lines().filter(|l| l.starts_with("(text ")).count();
            groups += saved
                .lines()
                .filter(|l| l.starts_with("(format ") && l.contains(" (font "))
                .count();
            alone += saved
                .lines()
                .filter(|l| l.starts_with("(format ") && l.contains(" (fill "))
                .count();
            assert!(m.step(0).done);
        }
    }
    // Every record of a dressed grid lists its looks' formats, three saves of
    // twenty-five grids a sheet (KERNEL.58).
    assert!(
        alone >= 75,
        "too few formats of groups alone for the law to hold over: {alone}"
    );
    // Measured 2026-10-17 (KERNEL.47): 318 text rows in the saves.
    assert!(
        texts >= 150,
        "too few text rows for the law to hold over: {texts}"
    );
    // Measured 2026-10-21 (KERNEL.50): 126 format rows saying a font,
    // an alignment and a border in the saves.
    assert!(
        groups >= 60,
        "too few format rows saying a font for the law to hold over: {groups}"
    );
}

#[test]
fn a_frame_stepped_in_slices_is_the_frame_stepped_whole() {
    for seed in 1..=50u64 {
        let mut r = Rng::new(seed);
        let rows = grid_rows(&mut r);
        let mut whole = load(&rows, &format!("seed {seed}"));
        let mut sliced = load(&rows, &format!("seed {seed}"));
        for frame in 1..=3 {
            assert!(whole.step(0).done);
            let mut done = false;
            for _ in 0..1000 {
                if sliced.step(1 + r.below(4)).done {
                    done = true;
                    break;
                }
            }
            assert!(
                done,
                "seed {seed}, frame {frame}: the slices never finished"
            );
            assert_eq!(
                save(&sliced),
                save(&whole),
                "seed {seed}, frame {frame}\n{rows}"
            );
        }
    }
}

#[test]
fn a_save_resumed_and_stepped_once_is_the_original_stepped_once_more() {
    for seed in 1..=50u64 {
        let mut r = Rng::new(seed);
        let rows = grid_rows(&mut r);
        let mut m = load(&rows, &format!("seed {seed}"));
        for _ in 0..1 + r.below(3) {
            assert!(m.step(0).done);
        }
        let mut again = load(&save(&m), &format!("seed {seed}'s save"));
        again
            .resume_at(m.frame())
            .unwrap_or_else(|e| panic!("seed {seed}: {}", e.text));
        assert!(m.step(0).done);
        assert!(again.step(0).done);
        assert_eq!(again.frame(), m.frame(), "seed {seed}");
        assert_eq!(save(&again), save(&m), "seed {seed}\n{rows}");
    }
}

/// A machine's fills: the fills record of every sheet a program sees
/// (KERNEL.49's decision 11), what a save prints.
fn fills(m: &Machine) -> String {
    (0..m.sheets())
        .filter_map(|i| m.sheet_name(i))
        .map(|name| match m.view("fills", name, None) {
            Ok(Viewed::Text(t)) => t,
            other => panic!("{other:?}"),
        })
        .collect()
}

#[test]
fn a_grid_loaded_from_its_fills_views_as_the_grid() {
    // KERNEL.49's decision 11, the free law: a grid's fills, each fill's
    // formula once over each of its rectangles, load as a grid whose view
    // is the grid's, row for row, and whose fills are the fills; and that
    // load resumed and stepped once is the grid stepped once more. Over the
    // laws' grids, fills written over them and cut by the writes between
    // frames.
    let mut ranged = 0;
    for seed in 1..=60u64 {
        let mut r = Rng::new(seed);
        let rows = grid_rows(&mut r);
        let mut m = load(&rows, &format!("seed {seed}"));
        let mut last = None;
        for frame in 1..=4 {
            for _ in 0..1 + r.below(3) {
                let write = write_between(&mut r, &mut last);
                m.write(&write)
                    .unwrap_or_else(|e| panic!("seed {seed}: {write}: {}", e.refusal.text));
            }
            assert!(m.step(0).done);
            let saved = fills(&m);
            ranged += saved
                .lines()
                .filter(|l| {
                    l.starts_with("(formula ")
                        && l.split('"').nth(3).is_some_and(|a| a.contains(':'))
                })
                .count();
            let what = format!("seed {seed}, frame {frame}\n{rows}");
            let mut again = load(&saved, &format!("{what}'s fills"));
            assert_eq!(save(&again), save(&m), "{what}");
            assert_eq!(fills(&again), saved, "{what}");
            again
                .resume_at(m.frame())
                .unwrap_or_else(|e| panic!("{what}: {}", e.text));
            assert!(m.step(0).done && again.step(0).done);
            assert_eq!(save(&again), save(&m), "{what}, stepped");
        }
    }
    assert!(
        ranged > 100,
        "{ranged} formula rows over rectangles: too few for the law to hold over"
    );
}

#[test]
fn two_machines_given_the_same_rows_show_the_same_frames() {
    for seed in 1..=50u64 {
        let mut r = Rng::new(seed);
        let rows = grid_rows(&mut r);
        let mut a = load(&rows, &format!("seed {seed}"));
        let mut b = load(&rows, &format!("seed {seed}"));
        for frame in 1..=3 {
            assert!(a.step(0).done && b.step(0).done);
            assert_eq!(save(&a), save(&b), "seed {seed}, frame {frame}\n{rows}");
            assert_eq!(plane(&a), plane(&b), "seed {seed}, frame {frame}\n{rows}");
        }
    }
}

/// A write between two frames: a formula over a rectangle of the grid,
/// reading the last frame and a number from its first cell, which becomes
/// one fill; the last such write again, which writes nothing where its
/// cells are as it left them; a number over a cell, perhaps a fill's
/// first, which gives it up; or a rectangle emptied, its values and its
/// formulas alike, a fill's first cell among them (KERNEL.46).
fn write_between(r: &mut Rng, last: &mut Option<String>) -> String {
    let (top, left) = (1 + r.below(ROWS), r.below(COLUMNS.len()));
    let bottom = top + r.below(ROWS - top + 1);
    let right = left + r.below(COLUMNS.len() - left);
    let first = format!("{}{top}", COLUMNS[left]);
    match r.below(5) {
        0 => format!("(cell \"{SHEET}\" \"{first}\" {})", r.below(10)),
        1 if last.is_some() => last.clone().unwrap_or_default(),
        2 => format!("(empty \"{SHEET}\" \"{first}:{}{bottom}\")", COLUMNS[right]),
        _ => {
            let write = format!(
                "(formula \"{SHEET}\" \"{first}:{}{bottom}\" \"={SHEET}.last!{first}*2+{}\")",
                COLUMNS[right],
                r.below(10)
            );
            *last = Some(write.clone());
            write
        }
    }
}

#[test]
fn a_grid_written_between_frames_is_planned_as_a_load_of_it() {
    let mut written = 0;
    for seed in 1..=50u64 {
        let mut r = Rng::new(seed);
        let rows = grid_rows(&mut r);
        let mut m = load(&rows, &format!("seed {seed}"));
        let mut last = None;
        for frame in 1..=4 {
            assert!(m.step(0).done);
            let write = write_between(&mut r, &mut last);
            let when = format!("seed {seed}, frame {frame}: {write}\n{rows}");
            m.write(&write)
                .unwrap_or_else(|e| panic!("{when}: {}", e.refusal.text));
            written += 1;
            assert!(m.step(0).done);
            let sheets = m.sheets();
            let mut workbook = m.workbook();
            workbook.sheets.truncate(sheets);
            let draft = Draft::of_workbook(&workbook);
            let mut again = Machine::new(draft, library::language())
                .unwrap_or_else(|e| panic!("{when}: line {}: {}", e.line, e.refusal.text));
            assert!(again.step(0).done);
            assert_eq!(m.census(), again.census(), "{when}");
        }
    }
    assert_eq!(written, 200);
}

// ---- 8. the ways a grid's formulas are written ---------------------------

/// The columns a value sheet holds, and the columns a fill covers.
const VALUES: &[&str] = &["A", "B", "C", "D", "E", "F", "G", "H"];

/// A fill's formula at its first cell, in row `top`: the value sheet's cells
/// around its own, a column held, a cell held, a range and a part every `$`
/// holds, the last frame's cells, and the cell above its own once it is
/// not the first row, under the language library's functions, the lookups
/// and the criteria among them over the value sheet's columns every `$`
/// holds, whose indexes a fill's cells share (KERNEL.8).
fn fill_expr(r: &mut Rng, top: usize, depth: u32) -> String {
    if depth >= 2 || r.below(3) == 0 {
        return match r.below(6) {
            0 => format!("V!{}{top}", r.pick(&["A", "B", "C"])),
            1 => format!("V!${}{}", r.pick(&["A", "B"]), top + r.below(2)),
            2 => format!("V!$A${}", 1 + r.below(5)),
            3 => format!("F.last!{}{top}", r.pick(&["C", "D", "E"])),
            4 if top > 1 => format!("C{}", top - 1),
            _ => r.below(10).to_string(),
        };
    }
    let e = |r: &mut Rng| fill_expr(r, top, depth + 1);
    match r.below(7) {
        6 => match r.below(4) {
            0 => format!("XLOOKUP({},V!$A$1:$A$5,V!$B$1:$B$5,-1)", e(r)),
            1 => format!("COUNTIF(V!$A$1:$B$5,{})", e(r)),
            // An array parameter given an expression (KERNEL.8, slice f).
            2 => format!("SUMPRODUCT(V!$A$1:$A$5*(V!$B$1:$B$5>{}))", e(r)),
            _ => format!("INDEX(V!$A$1:$B$5,MOD({},5)+1,2)", e(r)),
        },
        0 => format!("{}+{}", e(r), e(r)),
        1 => format!("{}*{}", e(r), e(r)),
        2 => format!("SUM(V!A{top}:B{})", top + 1),
        3 => format!("IF(V!$A$1>{},{},{})", r.below(5), e(r), e(r)),
        4 => format!("MOD({},7)", e(r)),
        _ => format!("MAX({},SUM(V!$A$1:$B$2))", e(r)),
    }
}

/// A grid of a value sheet `V` and a sheet `F` of fills over `C1:H{rows}`,
/// each a band of up to six rows written as one fill.
fn fill_rows(r: &mut Rng, rows: usize) -> String {
    let mut out = String::from("(sheet \"F\" visible)\n(sheet \"V\" visible)\n");
    for row in 1..=rows + 2 {
        for col in VALUES {
            if r.below(4) != 0 {
                out.push_str(&format!("(cell \"V\" \"{col}{row}\" {})\n", r.below(10)));
            }
        }
    }
    let mut top = 1;
    while top <= rows {
        let bottom = (top + r.below(6)).min(rows);
        let f = fill_expr(r, top, 0);
        out.push_str(&format!("(formula \"F\" \"C{top}:H{bottom}\" \"={f}\")\n"));
        top = bottom + 1;
    }
    out
}

/// A grid's rows with each fill written `"rows"` one fill a row, `"cols"`
/// one fill a column, or `"cells"` one formula a cell, each with a text of
/// its own that computes the same value; each part's text the fill's moved
/// to the part's first cell, as the fill reads there.
fn written(rows: &str, how: &str) -> String {
    let mut out = String::new();
    let mut n = 0;
    for line in rows.lines() {
        let fill = read_forms(line).ok().and_then(|forms| match forms.first() {
            Some(Form::List(l)) => match l.items.as_slice() {
                [Form::Sym(head), Form::Str(sheet), Form::Str(addr), Form::Str(text)]
                    if head == "formula" =>
                {
                    Some((sheet.clone(), parse_a1_range(addr)?, text.clone()))
                }
                _ => None,
            },
            _ => None,
        });
        let Some((sheet, r, text)) = fill.filter(|f| f.1.cells() > 1) else {
            out.push_str(line);
            out.push('\n');
            continue;
        };
        let moved = |row: u32, col: u32| {
            let (d_row, d_col) = (i64::from(row - r.top), i64::from(col - r.left));
            shift_a1_references(&text[1..], d_row, d_col)
        };
        let mut put = |part: A1Range, text: String| {
            out.push_str(&format!(
                "(formula {} {} {})\n",
                quoted(&sheet),
                quoted(&part.text()),
                quoted(&text)
            ));
        };
        for row in r.top..=r.bottom {
            for col in r.left..=r.right {
                let (first_row, first_col) = (row == r.top, col == r.left);
                match how {
                    "rows" if first_col => put(
                        A1Range {
                            top: row,
                            bottom: row,
                            ..r
                        },
                        format!("={}", moved(row, col)),
                    ),
                    "cols" if first_row => put(
                        A1Range {
                            left: col,
                            right: col,
                            ..r
                        },
                        format!("={}", moved(row, col)),
                    ),
                    "cells" => {
                        n += 1;
                        let cell = A1Range {
                            top: row,
                            left: col,
                            bottom: row,
                            right: col,
                        };
                        put(cell, format!("=({})+0*{n}", moved(row, col)));
                    }
                    _ => {}
                }
            }
        }
    }
    out
}

/// A machine's value rows, every sheet a program sees: what a formula a
/// cell with a text of its own computes alike.
fn values(m: &Machine) -> Vec<String> {
    save(m)
        .lines()
        .filter(|l| l.starts_with("(value "))
        .map(str::to_string)
        .collect()
}

#[test]
fn a_grid_s_frames_are_the_same_however_its_formulas_are_written() {
    let mut indexed = 0;
    for seed in 1..=30u64 {
        let mut r = Rng::new(seed);
        let rows = 8 + r.below(17);
        let grid = fill_rows(&mut r, rows);
        let ways = ["one", "rows", "cols", "cells"];
        let mut machines: Vec<Machine> = ways
            .iter()
            .map(|&how| {
                let text = if how == "one" {
                    grid.clone()
                } else {
                    written(&grid, how)
                };
                load(&text, &format!("seed {seed}, {how}"))
            })
            .collect();
        for frame in 1..=4 {
            for m in &mut machines {
                assert!(m.step(0).done);
            }
            let when = format!("seed {seed}, frame {frame}");
            let one = save(&machines[0]);
            assert_eq!(save(&machines[1]), one, "{when}, by rows\n{grid}");
            assert_eq!(save(&machines[2]), one, "{when}, by columns\n{grid}");
            assert_eq!(
                values(&machines[3]),
                values(&machines[0]),
                "{when}, a cell each\n{grid}"
            );
            let cell = format!("{}{}", r.pick(VALUES), 1 + r.below(rows + 2));
            let write = format!("(cell \"V\" \"{cell}\" {})", r.below(10));
            for m in &mut machines {
                m.write(&write)
                    .unwrap_or_else(|e| panic!("{when}: {write}: {}", e.refusal.text));
            }
        }
        if rows >= 16 && machines[1].census().contains(" (most ") {
            indexed += 1;
        }
    }
    assert!(
        indexed >= 8,
        "{indexed} grids written by rows were indexed: too few for the law to hold over"
    );
}

// ---- 9. a window's values ------------------------------------------------

/// A grid's rows dressed: formats, and a `style` or a `sentence` row after
/// some of its written cells, so that the rows the values keep beside a
/// formula's stand in the records (KERNEL.37). Three of the formats hold
/// codes, a number's, a sign's and a text's, and two looks map a value to
/// them, so that a cell's `text` row stands in the records too (KERNEL.47);
/// two say a font, an alignment and borders, so that their groups stand in
/// the records (KERNEL.50); and two looks' formats are of groups alone, a
/// fill and a text's color, and a number format, so that they stand in the
/// records, and a `text` row drawn under one or under the cell's own
/// (KERNEL.58).
fn dressed(r: &mut Rng, rows: &str) -> String {
    let cell = format!("(cell \"{SHEET}\" \"");
    let formula = format!("(formula \"{SHEET}\" \"");
    let mut out = String::new();
    for line in rows.lines() {
        out.push_str(line);
        out.push('\n');
        if line.starts_with("(sheet ") {
            out.push_str("(format 1 \"F7F4FC\" general nowrap (font bold 14 \"6B4FC8\" underline (family \"Consolas\" mono)) (align center middle) (border (left thin) (bottom double \"FF0000\")))\n");
            out.push_str("(format 2 none \"0.00\" nowrap (font not-italic 9.5 not-underline strike) (align right top) (border (top medium-dash-dot)))\n");
            out.push_str("(format 3 none \"#,##0.0;(#,##0.0);\\\"zero\\\"\" nowrap)\n");
            out.push_str("(format 4 \"E2D8F6\" \"0;-0;0;\\\"<\\\"@\\\">\\\"\" nowrap)\n");
            out.push_str("(format 5 (fill \"FFE699\") (font \"800020\"))\n");
            out.push_str("(format 6 (number \"0.0\"))\n");
            out.push_str(&format!(
                "(look \"{SHEET}\" 0 3)\n(look \"{SHEET}\" \"t1\" 4)\n(look \"{SHEET}\" 1 5)\n(look \"{SHEET}\" 2 6)\n"
            ));
        }
        let Some(addr) = line
            .strip_prefix(&cell)
            .or_else(|| line.strip_prefix(&formula))
            .and_then(|rest| rest.split('"').next())
        else {
            continue;
        };
        if r.below(3) == 0 {
            let style = 1 + r.below(4);
            out.push_str(&format!("(style \"{SHEET}\" \"{addr}\" {style})\n"));
        }
        if r.below(3) == 0 {
            let row = 1 + r.below(9);
            out.push_str(&format!("(sentence \"{SHEET}\" \"{addr}\" {row})\n"));
        }
    }
    out
}

/// A window of a sheet, as a projection prints it.
fn record(m: &Machine, projection: &str, sheet: &str, window: Option<&str>) -> String {
    match m.view(projection, sheet, window) {
        Ok(Viewed::Text(t)) => t,
        other => panic!("{projection} {sheet} {window:?}: {other:?}"),
    }
}

/// A record's lines less its `formula` lines.
fn less_formulas(record: &str) -> String {
    record
        .lines()
        .filter(|l| !l.starts_with("(formula "))
        .map(|l| format!("{l}\n"))
        .collect()
}

/// A record's window and extent rows.
fn header(record: &str) -> Vec<&str> {
    record
        .lines()
        .filter(|l| l.starts_with("(window ") || l.starts_with("(extent "))
        .collect()
}

/// The cells of a grid record keeping a format and nothing else (KERNEL.46):
/// those with a `style` row and no `cell`, `formula` or `value` row, which the
/// workbook a machine lends holds no cell for, the file model holding no empty
/// content (`KERNEL.57`'s *Found*).
fn formats_alone(record: &str) -> Vec<(u32, u32)> {
    let (mut styled, mut held) = (BTreeSet::new(), BTreeSet::new());
    for line in record.lines() {
        let Ok(forms) = read_forms(line) else {
            continue;
        };
        let Some(Form::List(l)) = forms.first() else {
            continue;
        };
        let [Form::Sym(head), Form::Str(_), Form::Str(addr), ..] = l.items.as_slice() else {
            continue;
        };
        let Some(r) = parse_a1_range(addr) else {
            continue;
        };
        match head.as_str() {
            "style" => styled.insert((r.top, r.left)),
            "cell" | "formula" | "value" => held.insert((r.top, r.left)),
            _ => false,
        };
    }
    styled.difference(&held).copied().collect()
}

/// A walked record's window and extent rows, its extent grown by the cells
/// keeping a format alone (KERNEL.46), as the machine's extent holds them.
fn header_beside(walked: &str, name: &str, alone: &[(u32, u32)]) -> Vec<String> {
    if alone.is_empty() {
        return header(walked).into_iter().map(str::to_string).collect();
    }
    let prefix = format!("(extent {} ", quoted(name));
    let mut extent = header(walked)
        .into_iter()
        .find_map(|l| l.strip_prefix(&prefix)?.strip_suffix(')'))
        .and_then(|e| parse_a1_range(e.trim_matches('"')));
    for &(row, col) in alone {
        extent = Some(match extent {
            None => A1Range {
                top: row,
                left: col,
                bottom: row,
                right: col,
            },
            Some(e) => A1Range {
                top: e.top.min(row),
                left: e.left.min(col),
                bottom: e.bottom.max(row),
                right: e.right.max(col),
            },
        });
    }
    let e = extent.expect("a cell grew it");
    vec![
        format!("(window {} {})", quoted(name), quoted(&e.text())),
        format!("(extent {} {})", quoted(name), quoted(&e.text())),
    ]
}

/// Every sheet's values, twins included, held to its grid record less its
/// formula lines, whole and through a window; and each whole record's window
/// and extent, read from the extents the machine keeps, held to the sheet's
/// walked in a copy of the workbook, the cells keeping a format alone beside
/// the walk (KERNEL.46). The records held, counted.
fn values_held(m: &mut Machine, when: &str) -> usize {
    let names: Vec<String> = (0..)
        .map_while(|i| m.sheet_name(i).map(str::to_string))
        .collect();
    let mut held = 0;
    let mut wholes = Vec::new();
    for name in &names {
        for window in [None, Some("B2:D4")] {
            let grid = record(m, "grid", name, window);
            let shown = record(m, "values", name, window);
            assert_eq!(shown, less_formulas(&grid), "{when}: {name} {window:?}");
            held += 1;
            if window.is_none() {
                wholes.push(grid);
            }
        }
    }
    let book = m.workbook();
    for (name, grid) in names.iter().zip(&wholes) {
        let w = window_of(&book, name, None).expect("a sheet the machine holds");
        let walked = view_text(&book, &w);
        assert_eq!(
            header(grid),
            header_beside(&walked, name, &formats_alone(grid)),
            "{when}: {name}'s window and extent"
        );
    }
    held
}

#[test]
fn a_window_s_values_are_its_grid_less_its_formula_rows() {
    let mut held = 0;
    let mut texts = 0;
    let count = |m: &Machine| {
        record(m, "values", SHEET, None)
            .lines()
            .filter(|l| l.starts_with("(text "))
            .count()
    };
    for seed in 1..=50u64 {
        let mut r = Rng::new(seed);
        let rows = grid_rows(&mut r);
        let rows = dressed(&mut r, &rows);
        let mut m = load(&rows, &format!("seed {seed}"));
        let mut last = None;
        for frame in 0..=4 {
            if frame > 0 {
                assert!(m.step(0).done);
            }
            held += values_held(&mut m, &format!("seed {seed}, frame {frame}\n{rows}"));
            texts += count(&m);
            let write = write_between(&mut r, &mut last);
            let when = format!("seed {seed}, frame {frame}: {write}\n{rows}");
            m.write(&write)
                .unwrap_or_else(|e| panic!("{when}: {}", e.refusal.text));
            held += values_held(&mut m, &when);
            texts += count(&m);
        }
    }
    // Fifty grids, five frames, before and after a write, two sheets (the
    // grid's and its twin), each whole and through a window.
    assert_eq!(held, 50 * 5 * 2 * 2 * 2);
    // Measured 2026-10-17 (KERNEL.47): 2,181 text rows in the values.
    assert!(
        texts >= 1000,
        "too few text rows for the law to hold over: {texts}"
    );
}

// ---- 10. a frame's end at any share -------------------------------------

/// A grid most of whose cells change at every frame, and its rows: a sheet
/// `G` of value cells in column A and formulas over `B1:F{rows}` in bands,
/// each band one formula, most reading the cell `T!A1` a test writes before
/// every frame, some reading `G`'s twin, some a text and a number by turns,
/// some keeping their values; in some grids a value cell far off, so that
/// `G` is too sparse for an array (KERNEL.36).
fn churning_rows(r: &mut Rng) -> (String, usize) {
    let rows = 4 + r.below(40);
    let mut out =
        String::from("(sheet \"T\" visible)\n(cell \"T\" \"A1\" 0)\n(sheet \"G\" visible)\n");
    for row in 1..=rows {
        if r.below(3) != 0 {
            out.push_str(&format!("(cell \"G\" \"A{row}\" {})\n", r.below(10)));
        }
    }
    let mut top = 1;
    while top <= rows {
        let bottom = (top + r.below(5)).min(rows);
        let (a, b) = (1 + r.below(9), 1 + r.below(9));
        let f = match r.below(6) {
            0 => format!("ROW()*{a}+COLUMN()"),
            1 => format!("IF(MOD(T!$A$1+ROW(),2)=0,\"t\"&ROW(),ROW()*{a})"),
            2 => format!("G.last!{}{top}+T!$A$1", r.pick(&["B", "C", "D", "E", "F"])),
            3 => format!("MOD(T!$A$1*{a}+ROW()*{b}+COLUMN(),97)+$A{top}"),
            _ => format!("MOD(T!$A$1*{a}+ROW()*{b}+COLUMN(),97)"),
        };
        out.push_str(&format!(
            "(formula \"G\" \"B{top}:F{bottom}\" {})\n",
            quoted(&format!("={f}"))
        ));
        top = bottom + 1;
    }
    if r.below(3) == 0 {
        out.push_str("(cell \"G\" \"AZ999\" 1)\n");
    }
    (out, rows)
}

/// A record's data by cell, each datum printed again: the rows headed by
/// one of `heads`, a value cell's `cell` row or a formula's `value` row.
fn data(record: &str, heads: &[&str]) -> BTreeMap<String, String> {
    read_forms(record)
        .expect("a record reads")
        .iter()
        .filter_map(|f| match f {
            Form::List(l) => match l.items.as_slice() {
                [Form::Sym(h), Form::Str(_), Form::Str(addr), datum]
                    if heads.contains(&h.as_str()) =>
                {
                    Some((addr.clone(), write_datum(datum)))
                }
                _ => None,
            },
            _ => None,
        })
        .collect()
}

#[test]
fn each_twin_is_its_sheet_s_values_however_many_cells_a_frame_changes() {
    let mut checked = 0;
    for seed in 1..=40u64 {
        let mut r = Rng::new(seed ^ 0x36);
        let (rows, n) = churning_rows(&mut r);
        let mut m = load(&rows, &format!("seed {seed}"));
        for frame in 1..=8 {
            let when = format!("seed {seed}, frame {frame}\n{rows}");
            let mut writes = vec![format!("(cell \"T\" \"A1\" {frame})")];
            match r.below(6) {
                0 => writes.push(format!(
                    "(cell \"G\" \"A{}\" {})",
                    1 + r.below(n),
                    r.below(10)
                )),
                1 => writes.push(format!(
                    "(cell \"G\" \"{}{}\" 5)",
                    r.pick(&["B", "C", "D", "E", "F"]),
                    1 + r.below(n)
                )),
                _ => {}
            }
            for w in &writes {
                m.write(w)
                    .unwrap_or_else(|e| panic!("{when}: {w}: {}", e.refusal.text));
            }
            assert!(m.step(0).done);
            let grid = |name: &str| match m.view("grid", name, None) {
                Ok(Viewed::Text(t)) => t,
                other => panic!("{when}: {other:?}"),
            };
            for sheet in ["T", "G"] {
                let values: BTreeMap<String, String> = data(&grid(sheet), &["cell", "value"])
                    .into_iter()
                    .filter(|(_, d)| !d.starts_with("(not-computed"))
                    .collect();
                let twin = data(&grid(&format!("{sheet}.last")), &["cell"]);
                assert_eq!(twin, values, "{when}: {sheet}'s twin");
            }
            let kept = match m.view("plane", "G", Some("A1:F44")) {
                Ok(Viewed::Bytes(b)) => b,
                other => panic!("{when}: {other:?}"),
            };
            let again = load(&save(&m), &format!("{when}: its save"));
            match again.view("plane", "G", Some("A1:F44")) {
                Ok(Viewed::Bytes(b)) => assert_eq!(kept, b, "{when}: G's plane"),
                other => panic!("{when}: {other:?}"),
            }
            checked += 1;
        }
    }
    assert_eq!(checked, 320);
}

// ---- 11. a window's changes ---------------------------------------------

/// The cell a record's row belongs to: a `cell`, `value`, `text`, `style`,
/// `sentence` or `empty` row's.
fn cell_of(line: &str) -> Option<(u32, u32)> {
    let forms = read_forms(line).ok()?;
    let Some(Form::List(l)) = forms.first() else {
        return None;
    };
    match l.items.as_slice() {
        [Form::Sym(head), Form::Str(_), Form::Str(addr), ..]
            if matches!(
                head.as_str(),
                "cell" | "value" | "spill" | "text" | "style" | "sentence" | "empty"
            ) =>
        {
            let r = parse_a1_range(addr)?;
            Some((r.top, r.left))
        }
        _ => None,
    }
}

/// A record's rows before its cells', and each cell's rows.
fn rows_by_cell(record: &str) -> (String, BTreeMap<(u32, u32), String>) {
    let mut head = String::new();
    let mut cells: BTreeMap<(u32, u32), String> = BTreeMap::new();
    for line in record.lines() {
        match cell_of(line) {
            Some(cell) => cells
                .entry(cell)
                .or_default()
                .push_str(&format!("{line}\n")),
            None => head.push_str(&format!("{line}\n")),
        }
    }
    (head, cells)
}

/// The rows a changes answer gives each cell it names, none for an
/// `empty` row's; `None` for changes answered whole.
fn given(changes: &str) -> Option<BTreeMap<(u32, u32), String>> {
    let mut lines = changes.lines();
    if lines.next()?.ends_with(" whole)") {
        return None;
    }
    let mut given: BTreeMap<(u32, u32), String> = BTreeMap::new();
    for line in lines {
        let cell = cell_of(line).unwrap_or_else(|| panic!("a changes row names a cell: {line}"));
        let rows = given.entry(cell).or_default();
        if !line.starts_with("(empty ") {
            rows.push_str(&format!("{line}\n"));
        }
    }
    Some(given)
}

/// A values record patched by a window's changes, as a host patches the
/// record it holds: each cell the changes name has its rows replaced with
/// theirs, an `empty` row taking them away, every cell in the record's
/// order; `None` for changes answered whole.
fn patched(record: &str, changes: &str) -> Option<String> {
    let (head, mut cells) = rows_by_cell(record);
    for (cell, rows) in given(changes)? {
        match rows.is_empty() {
            true => cells.remove(&cell),
            false => cells.insert(cell, rows),
        };
    }
    Some(head + &cells.into_values().collect::<String>())
}

/// The windows the law is held over: every sheet's and twin's, whole and
/// through three windows, the last one of law 11's own grids' values that
/// a record spells alike.
fn change_windows(m: &Machine) -> Vec<(String, Option<&'static str>)> {
    (0..)
        .map_while(|i| m.sheet_name(i).map(str::to_string))
        .flat_map(|s| [None, Some("B2:D4"), Some("A3:F3"), Some("C4:C9")].map(|w| (s.clone(), w)))
        .collect()
}

fn values_of(m: &Machine, windows: &[(String, Option<&str>)]) -> Vec<String> {
    windows
        .iter()
        .map(|(s, w)| record(m, "values", s, *w))
        .collect()
}

/// The windows held: patched, still among them, and answered whole.
#[derive(Debug, Default)]
struct Held {
    patched: usize,
    still: usize,
    whole: usize,
    /// The `text` rows the changes of the windows patched gave (KERNEL.47).
    texts: usize,
    /// The `spill` rows the changes of the windows patched gave (KERNEL.55).
    spills: usize,
}

/// The law at one moment: each window's values at `base`, the frame before
/// the last complete one, patched by its changes, against its values now.
/// The changes' first row names the window as the values' own `window` row
/// does, and the two frames.
fn changes_held(
    m: &Machine,
    windows: &[(String, Option<&str>)],
    base: &[String],
    held: &mut Held,
    when: &str,
) {
    let at = m.frame();
    for ((sheet, window), was) in windows.iter().zip(base) {
        let changes = record(m, "changes", sheet, *window);
        let now = record(m, "values", sheet, *window);
        let named = now
            .lines()
            .find_map(|l| l.strip_prefix("(window ").and_then(|w| w.strip_suffix(')')))
            .expect("a window row");
        let head = changes.lines().next().expect("a changes row");
        let frames = format!("(changes {named} {} {at} ", at.saturating_sub(1));
        assert!(
            head.starts_with(&frames),
            "{when}: {sheet} {window:?}: {head}"
        );
        match patched(was, &changes) {
            None => held.whole += 1,
            Some(got) => {
                assert_eq!(got, now, "{when}: {sheet} {window:?} patched by\n{changes}");
                let n: usize = head[frames.len()..head.len() - 1].parse().expect("a count");
                assert_eq!(
                    n == 0,
                    *was == now,
                    "{when}: {sheet} {window:?}: no cell named exactly when still\n{changes}"
                );
                // And a cell named exactly when its rows changed.
                let (_, before) = rows_by_cell(was);
                let (_, after) = rows_by_cell(&now);
                let changed = given(&changes).expect("not whole");
                assert_eq!(
                    changed.len(),
                    n,
                    "{when}: {sheet} {window:?}: the count\n{changes}"
                );
                for cell in changed.keys() {
                    assert_ne!(
                        before.get(cell),
                        after.get(cell),
                        "{when}: {sheet} {window:?}: {cell:?} named, its rows as they were\n{changes}"
                    );
                }
                held.patched += 1;
                held.texts += changes.lines().filter(|l| l.starts_with("(text ")).count();
                held.spills += changes.lines().filter(|l| l.starts_with("(spill ")).count();
                held.still += usize::from(n == 0);
            }
        }
    }
}

/// One grid's frames under the law: before each, the rows `writes` gives
/// written; then the frame stepped in slices of `budget` cells, 0 for one
/// step; the law held after the writes, while the frame yields, and after
/// it.
fn changes_over(
    m: &mut Machine,
    frames: u64,
    budget: usize,
    writes: &mut dyn FnMut(u64) -> Vec<String>,
    held: &mut Held,
    what: &str,
) {
    let windows = change_windows(m);
    let mut base: Option<Vec<String>> = None;
    let mut at = values_of(m, &windows);
    for frame in 1..=frames {
        for w in writes(frame) {
            m.write(&w)
                .unwrap_or_else(|e| panic!("{what}, frame {frame}: {w}: {}", e.refusal.text));
        }
        if let Some(b) = &base {
            changes_held(
                m,
                &windows,
                b,
                held,
                &format!("{what}, before frame {frame}"),
            );
        }
        if !m.step(budget).done {
            if let Some(b) = &base {
                changes_held(
                    m,
                    &windows,
                    b,
                    held,
                    &format!("{what}, during frame {frame}"),
                );
            }
            while !m.step(budget).done {}
        }
        let was = std::mem::replace(&mut at, values_of(m, &windows));
        changes_held(m, &windows, &was, held, &format!("{what}, frame {frame}"));
        base = Some(was);
    }
}

/// A grid whose formulas turn at every frame between values their records
/// spell alike: 0 and -0, read from cells holding them, in `C1:C{n}`, more
/// than the 64 a frame's end keeps in some grids; and reasons, one range
/// and another where one value is wanted, in `D1:D3`.
fn spelled_rows(r: &mut Rng) -> String {
    let n = 1 + r.below(80);
    let mut out = String::from(concat!(
        "(sheet \"Z\" visible)\n(cell \"Z\" \"A1\" 0)\n(cell \"Z\" \"A2\" -0)\n",
        "(formula \"Z\" \"B1\" \"=IF(Z.last!B1=1,0,1)\")\n",
        "(formula \"Z\" \"D1:D3\" \"=IF($B$1=1,X1:X2,Y1:Y2)\")\n",
        "(cell \"Z\" \"E1:E5\" 4)\n",
    ));
    out.push_str(&format!(
        "(formula \"Z\" \"C1:C{n}\" \"=IF($B$1=1,$A$1,$A$2)\")\n"
    ));
    out
}

#[test]
fn a_window_s_values_patched_by_its_changes_are_its_values_now() {
    // Each family's windows counted apart, so that each is held patched,
    // changing and still, and answered whole.
    let mut held: [Held; 5] = Default::default();
    // Law 9's grids, dressed, written before every second frame as law 7
    // writes them, some stepped in slices.
    for seed in 1..=50u64 {
        let mut r = Rng::new(seed ^ 0x42);
        let rows = grid_rows(&mut r);
        let rows = dressed(&mut r, &rows);
        let mut m = load(&rows, &format!("seed {seed}"));
        let budget = [0, 1, 3, 7][r.below(4)];
        let mut last = None;
        let mut writes = |frame: u64| match frame % 2 {
            0 => vec![write_between(&mut r, &mut last)],
            _ => Vec::new(),
        };
        let what = format!("seed {seed}\n{rows}");
        changes_over(&mut m, 6, budget, &mut writes, &mut held[0], &what);
    }
    // Law 10's, most of whose cells change at every frame, past the room a
    // frame's end keeps in some.
    for seed in 1..=40u64 {
        let mut r = Rng::new(seed ^ 0x4242);
        let (rows, n) = churning_rows(&mut r);
        let mut m = load(&rows, &format!("seed {seed}"));
        let budget = [0, 5, 40][r.below(3)];
        let mut writes = |frame: u64| {
            let mut w = vec![format!("(cell \"T\" \"A1\" {frame})")];
            if r.below(3) == 0 {
                w.push(format!(
                    "(cell \"G\" \"A{}\" {})",
                    1 + r.below(n),
                    r.below(10)
                ));
            }
            w
        };
        let what = format!("churning seed {seed}\n{rows}");
        changes_over(&mut m, 8, budget, &mut writes, &mut held[1], &what);
    }
    // Law 8's fills, one written whole and one a cell each.
    for seed in 1..=20u64 {
        let mut r = Rng::new(seed ^ 0x8);
        let rows = 8 + r.below(17);
        let grid = fill_rows(&mut r, rows);
        for text in [grid.clone(), written(&grid, "cells")] {
            let mut m = load(&text, &format!("fills seed {seed}"));
            let mut writes = |_: u64| {
                let cell = format!("{}{}", r.pick(VALUES), 1 + r.below(rows + 2));
                vec![format!("(cell \"V\" \"{cell}\" {})", r.below(10))]
            };
            let what = format!("fills seed {seed}");
            changes_over(&mut m, 4, 0, &mut writes, &mut held[2], &what);
        }
    }
    // Values that turn between ones their records spell alike.
    for seed in 1..=20u64 {
        let mut r = Rng::new(seed ^ 0x5A);
        let rows = spelled_rows(&mut r);
        let mut m = load(&rows, &format!("spelled seed {seed}"));
        let mut writes = |frame: u64| match frame % 3 {
            0 => {
                let v = r.pick(&["0", "-0", "4", "\"t\""]);
                vec![format!("(cell \"Z\" \"E{}\" {v})", 1 + r.below(5))]
            }
            _ => Vec::new(),
        };
        let what = format!("spelled seed {seed}\n{rows}");
        changes_over(&mut m, 6, 0, &mut writes, &mut held[3], &what);
    }
    // Law 18's spills, written before every frame, some stepped in slices: a
    // spill's cells and its anchor named where it moves (KERNEL.55).
    for seed in 1..=40u64 {
        let mut r = Rng::new(seed ^ 0x5511);
        let rows = spill_rows(&mut r);
        let mut m = load(&rows, &format!("spills seed {seed}"));
        let budget = [0, 1, 3][r.below(3)];
        let mut writes = |_: u64| spill_writes(&mut r);
        let what = format!("spills seed {seed}\n{rows}");
        changes_over(&mut m, 6, budget, &mut writes, &mut held[4], &what);
    }
    // Measured 2026-10-15: patched 1,442, 7,833, 2,282 and 1,060, of which
    // still 670, 3,240, 1,924 and 135; whole 4,262, 4,343, 2,198 and 700.
    // The first family measured again 2026-10-17, its grids dressed with
    // codes (KERNEL.47): patched 1,851, still 834, whole 3,989. All four
    // measured again 2026-10-22, a cell added and a twin cell gained no
    // longer answering whole (KERNEL.56): patched 1,911, 9,535, 3,114 and
    // 1,060, of which still 813, 3,950, 2,585 and 398; whole 3,929, 2,641,
    // 1,366 and 700; 338 text rows.
    for (family, h) in ["grids", "churning", "fills", "spelled", "spills"]
        .iter()
        .zip(&held)
    {
        assert!(
            h.patched - h.still >= 150 && h.still >= 60 && h.whole >= 300,
            "{family}: too few windows of a kind for the law to hold over: {h:?}"
        );
    }
    // Measured 2026-10-17 (KERNEL.47), the grids' formats holding codes: 254
    // text rows in the changes of the windows patched.
    assert!(
        held[0].texts >= 120,
        "grids: too few text rows for the law to hold over: {:?}",
        held[0]
    );
    // Measured 2026-11-19 (KERNEL.55): the spills' windows patched 2,177, of
    // which still 1,488, and whole 2,543, a value written before every frame
    // lying in each whole window; 256 `spill` rows of anchors whose spill
    // moved in the changes of the windows patched. Measured again the same
    // day, the grids holding legacy array formulas over blocks (the fifth
    // slice's fourth part): patched 1,891, still 1,332, whole 2,749; 317
    // `spill` rows of anchors named.
    assert!(
        held[4].spills >= 120,
        "spills: too few anchors named for the law to hold over: {:?}",
        held[4]
    );
}

// ---- 12. a frame's own count ---------------------------------------------

/// Every formula cell's value of the last complete frame, by its place, read
/// through the machine's values as any caller reads them and spelled to the
/// bit, a -0 apart from a 0.
fn formula_values(m: &mut Machine) -> BTreeMap<CellId, String> {
    let sheets = m.sheets();
    let ids: Vec<CellId> = {
        let book = m.workbook();
        (0..sheets)
            .flat_map(|s| {
                book.sheets[s]
                    .cells
                    .iter()
                    .filter(|(_, cell)| is_formula(&cell.content))
                    .map(move |(&(row, col), _)| (s, row, col))
            })
            .collect()
    };
    let m: &Machine = m;
    ids.into_iter()
        .filter_map(|id| Some((id, format!("{:?}", Values::computed(m, id)?))))
        .collect()
}

/// The frames counted: changing and still; stepped in slices and yielding;
/// and settled, a frame stepped after a still one with no write before
/// either.
#[derive(Debug, Default)]
struct Counted {
    changing: usize,
    still: usize,
    yielded: usize,
    settled: usize,
}

/// A frame stepped in slices of `budget` cells, 0 for one step, its counts
/// during a yield the last complete frame's.
fn step_counted(m: &mut Machine, budget: usize, counted: &mut Counted, when: &str) {
    let last = (m.changed(), m.reached());
    if !m.step(budget).done {
        counted.yielded += 1;
        let now = (m.changed(), m.reached());
        assert_eq!(now, last, "{when}: the counts during a yield");
        while !m.step(budget).done {}
    }
}

/// A frame's counts held to its formulas' values before its first step and
/// after its last: the count the cells whose values differ, a value gained
/// or spelled otherwise; each sheet's its share, a twin's none, none past
/// the grid's sheets; and the cells computed no fewer than those changed
/// and no more than the formulas.
fn counts_held(
    m: &Machine,
    before: &BTreeMap<CellId, String>,
    after: &BTreeMap<CellId, String>,
    when: &str,
) {
    let mut by_sheet: BTreeMap<usize, usize> = BTreeMap::new();
    let ids: BTreeSet<&CellId> = before.keys().chain(after.keys()).collect();
    for id in ids {
        if before.get(id) != after.get(id) {
            *by_sheet.entry(id.0).or_default() += 1;
        }
    }
    let total: usize = by_sheet.values().sum();
    assert_eq!(m.changed(), total, "{when}: the count");
    let sheets = (0..).map_while(|i| m.sheet_name(i)).count();
    for s in 0..sheets {
        let share = by_sheet.get(&s).copied().unwrap_or(0);
        let name = m.sheet_name(s).unwrap_or_default();
        assert_eq!(m.changed_on(s), Some(share), "{when}: {name}'s count");
    }
    assert_eq!(m.changed_on(sheets), None, "{when}: past the sheets");
    let (changed, reached) = (m.changed(), m.reached());
    assert!(
        changed <= reached && reached <= m.formulas().0,
        "{when}: {changed} changed of {reached} computed"
    );
}

/// The law over one grid's frames: before each, the rows `writes` gives
/// written; the frame stepped in slices of `budget` cells and its counts
/// held; and a frame that changed nothing with no write before it followed
/// by one more with none before it either, which changes nothing and leaves
/// every value as it was.
fn counts_over(
    m: &mut Machine,
    frames: u64,
    budget: usize,
    writes: &mut dyn FnMut(u64) -> Vec<String>,
    counted: &mut Counted,
    what: &str,
) {
    // Every count the machine answers: the frame's, each sheet's, the cells
    // it computed.
    let all = |m: &Machine| -> Vec<Option<usize>> {
        let sheets = (0..).map_while(|i| m.sheet_name(i)).count();
        let mut v: Vec<Option<usize>> = (0..sheets).map(|s| m.changed_on(s)).collect();
        v.extend([Some(m.changed()), Some(m.reached())]);
        v
    };
    for frame in 1..=frames {
        let rows = writes(frame);
        let kept = all(m);
        for w in &rows {
            m.write(w)
                .unwrap_or_else(|e| panic!("{what}, frame {frame}: {w}: {}", e.refusal.text));
        }
        let when = format!("{what}, frame {frame}");
        assert_eq!(
            all(m),
            kept,
            "{when}: the writes before it leave the counts"
        );
        let before = formula_values(m);
        step_counted(m, budget, counted, &when);
        let after = formula_values(m);
        counts_held(m, &before, &after, &when);
        match m.changed() {
            0 => counted.still += 1,
            _ => counted.changing += 1,
        }
        if rows.is_empty() && m.changed() == 0 {
            step_counted(m, budget, counted, &format!("{when}, settled"));
            assert_eq!(m.changed(), 0, "{when}: the frame after a fixed point");
            let again = formula_values(m);
            assert_eq!(again, after, "{when}: the values after a fixed point");
            counted.settled += 1;
        }
    }
}

#[test]
fn a_frame_s_count_is_the_formula_cells_whose_values_it_changed() {
    // Each family's frames counted apart, so that each is held changing,
    // and still, yielding and settled where its grids do.
    let mut counted: [Counted; 4] = Default::default();
    // Law 9's grids, dressed, written before every second frame as law 7
    // writes them, each stepped whole or in slices.
    for seed in 1..=50u64 {
        let mut r = Rng::new(seed ^ 0x48);
        let rows = grid_rows(&mut r);
        let rows = dressed(&mut r, &rows);
        let mut m = load(&rows, &format!("seed {seed}"));
        let budget = [0, 1, 7, 64][r.below(4)];
        let mut last = None;
        let mut writes = |frame: u64| match frame % 2 {
            0 => vec![write_between(&mut r, &mut last)],
            _ => Vec::new(),
        };
        let what = format!("seed {seed}, budget {budget}\n{rows}");
        counts_over(&mut m, 8, budget, &mut writes, &mut counted[0], &what);
    }
    // Law 10's, most of whose cells change while the cell they read is
    // written before every frame, and which settle or not once it is not.
    for seed in 1..=40u64 {
        let mut r = Rng::new(seed ^ 0x4848);
        let (rows, n) = churning_rows(&mut r);
        let mut m = load(&rows, &format!("churning seed {seed}"));
        let budget = [0, 7, 64][r.below(3)];
        let mut writes = |frame: u64| {
            if frame > 4 {
                return Vec::new();
            }
            let mut w = vec![format!("(cell \"T\" \"A1\" {frame})")];
            if r.below(3) == 0 {
                w.push(format!(
                    "(cell \"G\" \"A{}\" {})",
                    1 + r.below(n),
                    r.below(10)
                ));
            }
            w
        };
        let what = format!("churning seed {seed}, budget {budget}\n{rows}");
        counts_over(&mut m, 8, budget, &mut writes, &mut counted[1], &what);
    }
    // Law 8's fills, one written whole and one a cell each, their value
    // sheet written before the first frames and then not.
    for seed in 1..=20u64 {
        let mut r = Rng::new(seed ^ 0x88);
        let rows = 8 + r.below(17);
        let grid = fill_rows(&mut r, rows);
        for text in [grid.clone(), written(&grid, "cells")] {
            let mut m = load(&text, &format!("fills seed {seed}"));
            let mut writes = |frame: u64| match frame {
                1..=2 => {
                    let cell = format!("{}{}", r.pick(VALUES), 1 + r.below(rows + 2));
                    vec![format!("(cell \"V\" \"{cell}\" {})", r.below(10))]
                }
                _ => Vec::new(),
            };
            let what = format!("fills seed {seed}\n{text}");
            counts_over(&mut m, 6, 0, &mut writes, &mut counted[2], &what);
        }
    }
    // Law 11's values that turn between ones their records spell alike: 0
    // and -0, and a reason and another.
    for seed in 1..=20u64 {
        let mut r = Rng::new(seed ^ 0x5A48);
        let rows = spelled_rows(&mut r);
        let mut m = load(&rows, &format!("spelled seed {seed}"));
        let mut writes = |frame: u64| match frame % 3 {
            0 => {
                let v = r.pick(&["0", "-0", "4", "\"t\""]);
                vec![format!("(cell \"Z\" \"E{}\" {v})", 1 + r.below(5))]
            }
            _ => Vec::new(),
        };
        let what = format!("spelled seed {seed}\n{rows}");
        counts_over(&mut m, 6, 0, &mut writes, &mut counted[3], &what);
    }
    // Measured 2026-10-18, changing, still, yielding and settled: the grids
    // 374, 26, 155 and 16; the churning 234, 86, 256 and 86; the fills 91,
    // 149, none stepped in slices, and 128; the spelled 120 changing, their
    // first cell turning at every frame, so never still.
    let floors = [
        (180, 12, 75, 8),
        (115, 40, 125, 40),
        (45, 70, 0, 60),
        (60, 0, 0, 0),
    ];
    let families = ["grids", "churning", "fills", "spelled"];
    for ((family, c), floor) in families.iter().zip(&counted).zip(floors) {
        assert!(
            c.changing >= floor.0
                && c.still >= floor.1
                && c.yielded >= floor.2
                && c.settled >= floor.3,
            "{family}: too few frames of a kind for the law to hold over: {c:?}"
        );
    }
}

// ---- 13. far-apart cells of one text -------------------------------------

/// An expression written at `C1`: references moving over the value sheet
/// `V` and over the cell's own sheet left of it, a range moving with them,
/// held rectangles and parts, so that every copy of it reads as it does
/// where it is moved, and none reads a cell right of its own.
fn scattered_expr(r: &mut Rng, depth: u32) -> String {
    if depth >= 2 || r.below(3) == 0 {
        return match r.below(6) {
            0 => format!("V!{}{}", r.pick(&["A", "B", "C"]), 1 + r.below(2)),
            1 => format!("V!${}{}", r.pick(&["A", "B"]), 1 + r.below(2)),
            2 => format!("V!$A${}", 1 + r.below(5)),
            3 => format!("{}{}", r.pick(&["A", "B"]), 1 + r.below(2)),
            _ => r.below(10).to_string(),
        };
    }
    let e = |r: &mut Rng| scattered_expr(r, depth + 1);
    match r.below(6) {
        0 => format!("{}+{}", e(r), e(r)),
        1 => format!("{}*{}", e(r), e(r)),
        2 => format!("SUM(V!A1:B2)+{}", e(r)),
        3 => format!("IF(V!$A$1>{},{},{})", r.below(5), e(r), e(r)),
        4 => format!("MOD({},7)", e(r)),
        _ => format!("MAX({},SUM(V!$A$1:$B$2))", e(r)),
    }
}

/// A grid of far-apart cells of one text: a value sheet `V`, and sheets `F`
/// and `G` with values in columns A and B, on which a few texts are each
/// copied to scattered cells of columns C to J over 400 rows, a copy now and
/// then beside the one before it; each copy the text moved to its cell. The
/// grid's rows, and the same grid with each copy given a text of its own
/// (`+0*k`) that computes the same value; and whether a text's copies stand
/// far enough apart for its shape to be cut (KERNEL.54's line: a box more
/// than 64 rows or columns, its cells less than half of it).
fn scattered_rows(r: &mut Rng) -> (String, String, bool) {
    let mut head =
        String::from("(sheet \"F\" visible)\n(sheet \"G\" visible)\n(sheet \"V\" visible)\n");
    for row in 1..=402 {
        for col in ["A", "B", "C"] {
            if r.below(4) != 0 {
                head.push_str(&format!("(cell \"V\" \"{col}{row}\" {})\n", r.below(10)));
            }
        }
    }
    head.push_str("(cell \"F\" \"A1:B402\" 2)\n(cell \"G\" \"A1:B402\" 3)\n");
    let (mut one, mut own) = (head.clone(), head);
    let mut taken: BTreeSet<(&str, u32, u32)> = BTreeSet::new();
    let (mut n, mut cut) = (0, false);
    for _ in 0..2 + r.below(4) {
        let text = scattered_expr(r, 0);
        let mut at: Vec<(&str, u32, u32)> = Vec::new();
        for _ in 0..2 + r.below(9) {
            let cell = match at.last() {
                Some(&(sheet, row, col)) if r.below(4) == 0 => (sheet, row + 1, col),
                _ => (
                    *r.pick(&["F", "G"]),
                    1 + r.below(400) as u32,
                    3 + r.below(8) as u32,
                ),
            };
            if taken.insert(cell) {
                at.push(cell);
            }
        }
        for &(sheet, row, col) in &at {
            let a1 = A1Range {
                top: row,
                left: col,
                bottom: row,
                right: col,
            }
            .text();
            let moved = shift_a1_references(&text, i64::from(row) - 1, i64::from(col) - 3);
            n += 1;
            one.push_str(&format!(
                "(formula \"{sheet}\" \"{a1}\" {})\n",
                quoted(&format!("={moved}"))
            ));
            own.push_str(&format!(
                "(formula \"{sheet}\" \"{a1}\" {})\n",
                quoted(&format!("=({moved})+0*{n}"))
            ));
        }
        let span = |f: fn(&(&str, u32, u32)) -> u32| {
            let (lo, hi) = at
                .iter()
                .fold((u32::MAX, 0), |(lo, hi), c| (lo.min(f(c)), hi.max(f(c))));
            u64::from(hi - lo + 1)
        };
        let (rows, cols) = (span(|c| c.1), span(|c| c.2));
        let sheets: BTreeSet<&str> = at.iter().map(|c| c.0).collect();
        let area = rows * cols * sheets.len() as u64;
        cut |= (rows > 64 || cols > 64) && (at.len() as u64) * 2 < area;
    }
    (one, own, cut)
}

#[test]
fn far_apart_cells_of_one_text_compute_what_each_written_alone_computes() {
    let mut cut = 0;
    for seed in 1..=30u64 {
        let mut r = Rng::new(seed);
        let (one, own, any_cut) = scattered_rows(&mut r);
        cut += usize::from(any_cut);
        let mut pieced = load(&one, &format!("seed {seed}, one text a shape"));
        let mut alone = load(&own, &format!("seed {seed}, a text a copy"));
        for frame in 1..=5 {
            assert!(pieced.step(0).done && alone.step(0).done);
            assert_eq!(
                values(&pieced),
                values(&alone),
                "seed {seed}, frame {frame}\n{one}"
            );
            let write = match r.below(3) {
                0 => format!(
                    "(cell \"V\" \"{}{}\" {})",
                    r.pick(&["A", "B", "C"]),
                    1 + r.below(402),
                    r.below(10)
                ),
                _ => format!(
                    "(cell \"{}\" \"{}{}\" {})",
                    r.pick(&["F", "G"]),
                    r.pick(&["A", "B"]),
                    1 + r.below(402),
                    r.below(10)
                ),
            };
            for m in [&mut pieced, &mut alone] {
                m.write(&write).unwrap_or_else(|e| {
                    panic!("seed {seed}, frame {frame}: {write}: {}", e.refusal.text)
                });
            }
        }
    }
    assert!(
        cut >= 20,
        "{cut} grids of 30 held a text whose shape is cut: too few for the law to hold over"
    );
}

// ---- 14. a formula write's frame -------------------------------------------

/// Readers of a generated grid's sheet: of its formulas' texts and kinds, of
/// its cells' values, and of a twin of their own, each a formula no write below
/// writes over.
fn reach_readers() -> String {
    let mut out = String::from("(sheet \"X\" visible)\n");
    let last = format!("{}{ROWS}", COLUMNS[COLUMNS.len() - 1]);
    out.push_str(&format!(
        "(formula \"X\" \"A1\" \"=SUMPRODUCT(--ISFORMULA({SHEET}!A1:{last}))\")\n"
    ));
    for (k, col) in COLUMNS.iter().enumerate() {
        out.push_str(&format!(
            "(formula \"X\" \"B{0}\" \"=ISFORMULA({SHEET}!{col}{0})\")\n",
            k + 1
        ));
        out.push_str(&format!(
            "(formula \"X\" \"C{0}\" \"=IFERROR(LEN(FORMULATEXT({SHEET}!{col}{0})),-1)\")\n",
            k + 1
        ));
        out.push_str(&format!(
            "(formula \"X\" \"D{0}\" \"=IF(ISERROR({SHEET}!{col}{0}),0,1)\")\n",
            k + 1
        ));
    }
    out.push_str("(formula \"X\" \"E1:E4\" \"=X.last!E1+1\")\n");
    out
}

/// A formula write of the law's: a cell alone, a fill's part, a fill over fresh
/// cells, or a value over what stands there, or none.
fn reach_write(r: &mut Rng, last: &mut Option<String>) -> Option<String> {
    let at = |r: &mut Rng| format!("{}{}", COLUMNS[r.below(COLUMNS.len())], 1 + r.below(ROWS));
    Some(match r.below(7) {
        0 => format!(
            "(formula \"{SHEET}\" \"{}\" \"={SHEET}.last!{}+{}\")",
            at(r),
            at(r),
            r.below(9)
        ),
        1 => format!(
            "(formula \"{SHEET}\" \"{}\" \"=SUM({SHEET}.last!A1:A{})\")",
            at(r),
            1 + r.below(ROWS)
        ),
        2 => format!("(cell \"{SHEET}\" \"{}\" {})", at(r), r.below(9)),
        3 => format!(
            "(formula \"{SHEET}\" \"Z1:Z{}\" \"={}\")",
            1 + r.below(4),
            r.below(9)
        ),
        4 => write_between(r, last),
        // A cell reading itself, refused, and the plan made again.
        5 => {
            let a = at(r);
            format!("(formula \"{SHEET}\" \"{a}\" \"={a}\")")
        }
        _ => return None,
    })
}

#[test]
fn a_frame_after_a_formula_written_computes_what_a_whole_frame_computes() {
    let (mut frames, mut followed, mut formulas, mut refused, mut by_calc) = (0, 0, 0, 0, 0);
    for seed in 1..=60u64 {
        let mut r = Rng::new(seed ^ 0x6914);
        let rows = grid_rows(&mut r) + &reach_readers();
        let mut m = load(&rows, &format!("seed {seed}"));
        let mut whole = load(&rows, &format!("seed {seed}, whole"));
        let lib = library::language();
        let mut last = None;
        for frame in 1..=10 {
            let when = format!("seed {seed}, frame {frame}\n{rows}");
            // `Calc` over the grid as the frame begins, twins as sheets, at every
            // formula, where the last frame left no twin a reason.
            let was = formula_values(&mut m);
            let book = m.workbook();
            let calc = Calc::run(&book, &lib);
            let want: Option<BTreeMap<CellId, String>> =
                (!was.values().any(|v| v.contains("NotComputed"))).then(|| {
                    was.keys()
                        .map(|&id| (id, format!("{:?}", calc.computed(id).expect("computed"))))
                        .collect()
                });
            drop(calc);
            let budget = [0, 1, 7, 64][r.below(4)];
            while !m.step(budget).done {}
            whole.whole_next();
            assert!(whole.step(0).done);
            assert!(m.reached() <= whole.reached(), "{when}");
            assert_eq!(
                whole.reached(),
                whole.formulas().0,
                "{when}: its twin whole"
            );
            let now = formula_values(&mut m);
            assert_eq!(now, formula_values(&mut whole), "{when}");
            if let Some(want) = want {
                for (id, want) in &want {
                    assert_eq!(now.get(id), Some(want), "{when}: {id:?} against Calc");
                }
                by_calc += 1;
            }
            frames += 1;
            followed += usize::from(m.reached() < m.formulas().0);
            if let Some(w) = reach_write(&mut r, &mut last) {
                let (a, b) = (m.write(&w), whole.write(&w));
                assert_eq!(a.is_ok(), b.is_ok(), "{when}: {w}: {a:?} {b:?}");
                formulas += usize::from(a.is_ok() && w.contains("(formula"));
                refused += usize::from(a.is_err());
            }
        }
    }
    assert!(
        followed * 2 > frames && formulas > 100 && refused > 0 && by_calc > 50,
        "{followed} of {frames} frames followed, {formulas} formulas written, {refused} refused, \
         {by_calc} frames held to Calc: too few for the law to hold over"
    );
}

// ---- 15. a row's word -------------------------------------------------------

/// A grid of formulas each read as Excel 365 reads it typed, or not: numbers in
/// the first row and the cell `A2` that `INDEX` reads; in column J, a row each, a
/// text of the pool, some with the word and some the same text without, among them
/// answers of many and texts read back; and a few of column K written alike.
fn word_rows(r: &mut Rng) -> (String, usize) {
    const POOL: &[&str] = &[
        "=MAX(COLUMN(A1:F1))",
        "=SUM(COLUMN(A1:F1))",
        "=MAX(ROW(A1:A2))",
        "=COUNT(COLUMN(A1:F1))",
        "=SUMPRODUCT(COLUMN(A1:F1))",
        "=SUM(A1:F1*2)",
        "=SUM(ROW(A1:A2)*2)",
        "=COLUMN(A1:F1)",
        "=A1:F1",
        "=A1:F1*2",
        "=INDEX(A1:F1,1,A2)",
        "=SUM(IF(A1:F1>1,1,0))",
        "=TEXTJOIN(\",\",TRUE,COLUMN(A1:C1))",
        "=FORMULATEXT(H1)",
        "=ISFORMULA(A1:F1)",
        "=TYPE(A1:F1)",
        "=A1+1",
        "=ROW()",
    ];
    let mut out = format!("(sheet \"{SHEET}\" visible)\n");
    for col in COLUMNS {
        out.push_str(&format!("(cell \"{SHEET}\" \"{col}1\" {})\n", r.below(5)));
    }
    out.push_str(&format!("(cell \"{SHEET}\" \"A2\" {})\n", r.below(4)));
    out.push_str(&format!("(formula \"{SHEET}\" \"H1\" \"=A1*2\" dynamic)\n"));
    let mut worded = 1;
    for row in 1..=16 {
        for col in ["J", "K"] {
            if col == "K" && r.below(3) != 0 {
                continue;
            }
            let text = quoted(r.pick(POOL));
            let word = r.below(3) != 0;
            worded += usize::from(word);
            let word = if word { " dynamic" } else { "" };
            out.push_str(&format!(
                "(formula \"{SHEET}\" \"{col}{row}\" {text}{word})\n"
            ));
        }
    }
    (out, worded)
}

#[test]
fn a_row_s_word_keeps_its_formula_s_kind() {
    let (mut words, mut spills, mut read_otherwise) = (0, 0, 0);
    let lib = library::language();
    for seed in 1..=40u64 {
        let mut r = Rng::new(seed ^ 0x7015);
        let (rows, worded) = word_rows(&mut r);
        words += worded;
        let mut m = load(&rows, &format!("seed {seed}"));
        let when = format!("seed {seed}\n{rows}");
        // At every cell, what `Calc` computes over the grid it lends: the kinds
        // kept in it, and no twin read; each cell a spill laid among them, as
        // the machine lays it since KERNEL.55's fifth slice.
        let book = m.workbook();
        let want: Vec<(CellId, String)> = {
            let calc = Calc::run(&book, &lib);
            calc.cells()
                .into_iter()
                .filter(|id| id.0 == 0)
                .map(|id| (id, format!("{:?}", calc.computed(id).expect("computed"))))
                .collect()
        };
        assert!(m.step(0).done);
        for (id, want) in &want {
            let got = format!("{:?}", Values::computed(&m, *id).expect("computed"));
            assert_eq!(&got, want, "{when}: {id:?} against Calc");
            let formula = book.sheets[0]
                .cells
                .get(&(id.1, id.2))
                .is_some_and(|cell| is_formula(&cell.content));
            spills += usize::from(!formula);
        }
        // The grid's view and its fills load as the same kinds, stepped once.
        for text in [save(&m), fills(&m)] {
            let mut again = load(&text, &format!("seed {seed}'s record"));
            again
                .resume_at(m.frame())
                .unwrap_or_else(|e| panic!("{when}: {}", e.text));
            let mut once = load(&rows, &format!("seed {seed}"));
            assert!(once.step(0).done && once.step(0).done && again.step(0).done);
            assert_eq!(save(&again), save(&once), "{when}");
            // Against the same text written with no word, somewhere it reads otherwise.
            let plain = load(&rows.replace(" dynamic)", ")"), "the rows with no word");
            let mut plain = plain;
            assert!(plain.step(0).done && plain.step(0).done);
            read_otherwise += usize::from(values(&plain) != values(&once));
        }
    }
    assert!(
        words > 300 && spills > 50 && read_otherwise > 50,
        "{words} words, {spills} spills and {read_otherwise} grids that read otherwise with no \
         word: too few for the law to hold over"
    );
}

// ---- 16. a save's shape ------------------------------------------------

/// What a mutation may write: the reader's delimiters and its escape among
/// them, and what a longer character is.
const READER_CHARS: &[char] = &[
    '(', ')', '"', '\\', ';', '\n', '\r', ' ', '\t', 'a', '0', 'é', 'λ',
];

/// A text with a few of its characters taken out, changed or added.
fn mutated(r: &mut Rng, text: &[char]) -> String {
    let mut chars = text.to_vec();
    for _ in 0..1 + r.below(4) {
        let at = r.below(chars.len() + 1);
        match r.below(3) {
            0 if at < chars.len() => {
                chars.remove(at);
            }
            1 if at < chars.len() => chars[at] = *r.pick(READER_CHARS),
            _ => chars.insert(at, *r.pick(READER_CHARS)),
        }
    }
    chars.into_iter().collect()
}

/// Every list's line, depth first, which forms compared alike do not hold to.
fn lines_of(forms: &[Form]) -> Vec<u32> {
    let mut out = Vec::new();
    for form in forms {
        if let Form::List(l) = form {
            out.push(l.line);
            out.extend(lines_of(&l.items));
        }
    }
    out
}

/// A text held to the one reading: the same forms on the same lines and the
/// same heads, or the same refusal; which it was.
fn read_alike(text: &str) -> Result<usize, String> {
    match (read_forms(text), each_form(text)) {
        (Ok(forms), Ok(each)) => {
            let heads: Vec<(String, u32)> = each.heads().map(|(h, l)| (h.to_string(), l)).collect();
            let made: Vec<Form> = each.collect();
            assert_eq!(made, forms, "{text:?}");
            assert_eq!(lines_of(&made), lines_of(&forms), "{text:?}");
            let want: Vec<(String, u32)> = forms
                .iter()
                .filter_map(|f| {
                    let l = f.as_list()?;
                    match l.items.first() {
                        Some(Form::Sym(head)) => Some((head.clone(), l.line)),
                        _ => None,
                    }
                })
                .collect();
            assert_eq!(heads, want, "{text:?}");
            Ok(forms.len())
        }
        (Err(a), Err(b)) => {
            assert_eq!((&a.id, &a.text), (&b.id, &b.text), "{text:?}");
            Err(a.id)
        }
        (a, b) => panic!(
            "{text:?}: {:?} where {:?}",
            a.map(|f| f.len()),
            b.map(|f| f.count())
        ),
    }
}

#[test]
fn each_form_reads_what_read_forms_reads() {
    // The fixtures as they stand, with line feeds and with CR LF; a thousand
    // generated forms; slices of the fixtures with a few characters changed,
    // a form's delimiters, its escape and a longer character among them; and
    // lists nested either side of the limit, opened and closed unevenly.
    let mut refused: BTreeMap<String, usize> = BTreeMap::new();
    let mut read = 0;
    let mut note = |got: Result<usize, String>| match got {
        Ok(_) => read += 1,
        Err(id) => *refused.entry(id).or_default() += 1,
    };
    for text in [PRELUDE, GOLDEN] {
        let lf = text.replace("\r\n", "\n");
        note(read_alike(&lf));
        note(read_alike(&lf.replace('\n', "\r\n")));
    }
    let mut r = Rng::new(0x72);
    for _ in 0..1000 {
        note(read_alike(&form_text(&mut r, 0)));
    }
    for text in [PRELUDE, GOLDEN] {
        let chars: Vec<char> = text.chars().collect();
        for _ in 0..4000 {
            let from = r.below(chars.len());
            let to = (from + 1 + r.below(300)).min(chars.len());
            note(read_alike(&mutated(&mut r, &chars[from..to])));
        }
    }
    for open in 62..=66 {
        for closed in open - 2..=open + 1 {
            let spaced = if open % 2 == 0 { "\n" } else { " " };
            let text = format!("{}{}", "(a".repeat(open) + spaced, ")".repeat(closed));
            note(read_alike(&text));
        }
    }
    let counted = |id: &str| refused.get(id).copied().unwrap_or(0);
    assert!(
        read > 1000
            && counted("vla-unbalanced-parens") > 1000
            && counted("vla-unexpected-close-paren") > 1000
            && counted("vla-form-too-deep") > 3,
        "{read} texts read and {refused:?} refused: too few for the law to hold over"
    );
}

/// A board for a save (KERNEL.72): a sheet `B` wider than a value's run, its
/// bands of fills computing numbers along each row, runs of one number, texts
/// and errors, and a sheet `C` of a tall fill and of formulas alone, some seeds'
/// holding a cell far away, which makes its store a sparse sheet's; a sheet with
/// no cell; rows of values, formats over ranges and cells, a code's among them
/// so that the grid prints `text` rows, a look, and sentences.
fn board_rows(r: &mut Rng) -> String {
    let (wide, tall) = (34 + r.below(40) as u32, 3 + r.below(10) as u32);
    let last = column_letters(1 + wide);
    let mut out = String::from(concat!(
        "(sheet \"B\" visible)\n(sheet \"N\" hidden)\n(sheet \"C\" visible)\n",
        "(format 1 \"F7F4FC\" general nowrap)\n",
        "(format 2 none \"0.00\" nowrap)\n",
        "(format 3 (fill \"FFE699\"))\n",
        "(format 4 none \"#,##0.0;(#,##0.0);\\\"zero\\\"\" nowrap)\n",
        "(look \"B\" 7 3)\n",
    ));
    out.push_str(&format!("(cell \"B\" \"B1:{last}1\" {})\n", r.below(3)));
    for row in 2..=tall {
        out.push_str(&format!("(cell \"B\" \"A{row}\" {})\n", r.below(5)));
    }
    let mut top = 2;
    while top <= tall {
        let bottom = (top + r.below(3) as u32).min(tall);
        let k = 1 + r.below(5);
        let f = match r.below(5) {
            0 => format!("=IF($A{top}>2,0,MOD(B$1+COLUMN()*ROW(),{k}))"),
            1 => format!("=IF($A{top}>2,\\\"x\\\",\\\"y\\\")"),
            2 => format!("=IF($A{top}>2,1/0,B.last!B{top}+1)"),
            3 => format!("=B.last!B{top}*0"),
            _ => format!("=COLUMN()+ROW()*{k}"),
        };
        out.push_str(&format!(
            "(formula \"B\" \"B{top}:{last}{bottom}\" \"{f}\")\n"
        ));
        // A format over a band's columns, left and right of each other.
        let split = 2 + r.below(wide as usize - 1) as u32;
        let (a, b) = (column_letters(split), column_letters(split + 1));
        if r.below(3) != 0 {
            let style = r.below(5);
            out.push_str(&format!("(style \"B\" \"B{top}:{a}{bottom}\" {style})\n"));
        }
        if r.below(3) == 0 {
            let style = 1 + r.below(4);
            out.push_str(&format!(
                "(style \"B\" \"{b}{top}:{last}{bottom}\" {style})\n"
            ));
        }
        top = bottom + 1;
    }
    out.push_str(&format!("(sentence \"B\" \"A2\" {})\n", 1 + r.below(9)));
    let rows = 40 + r.below(200);
    out.push_str(&format!(
        "(formula \"C\" \"A1:B{rows}\" \"=ROW()*{}\")\n",
        r.below(3)
    ));
    out.push_str("(formula \"C\" \"D1\" \"=COLUMN(A1:B1)\" dynamic)\n");
    out.push_str("(formula \"C\" \"E1\" \"=SUM(A1:B9)\")\n");
    if r.below(3) == 0 {
        out.push_str("(cell \"C\" \"CV5000\" 1)\n");
    }
    out
}

/// A write between a board's frames: a value into a band, a fill over part of
/// one, or nothing.
fn board_write(r: &mut Rng) -> Option<String> {
    let (top, col) = (2 + r.below(3), column_letters(2 + r.below(30) as u32));
    match r.below(3) {
        0 => Some(format!("(cell \"B\" \"{col}{top}\" {})", r.below(9))),
        1 => {
            let right = column_letters(32 + r.below(2) as u32);
            Some(format!(
                "(formula \"B\" \"{col}{top}:{right}{}\" \"=$A{top}+1\")",
                top + r.below(2)
            ))
        }
        _ => None,
    }
}

/// The rows a machine's save printed before KERNEL.72, as far as a load tells:
/// each record's every sheet's row and head, its fills' `formula` rows, and the
/// values' rows, a `value`, a `text` and a `style` row a cell.
fn as_it_was(m: &Machine) -> String {
    let mut out = String::new();
    for name in (0..m.sheets()).filter_map(|i| m.sheet_name(i)) {
        let values = record(m, "values", name, None);
        let head = |l: &&str| {
            [
                "sheet",
                "window",
                "extent",
                "gridlines",
                "column",
                "row",
                "format",
                "look",
            ]
            .iter()
            .any(|h| l.starts_with(&format!("({h} ")))
        };
        for line in values.lines().filter(|l| head(l)) {
            out.push_str(line);
            out.push('\n');
        }
        let fills = record(m, "fills", name, None);
        for line in fills.lines().filter(|l| l.starts_with("(formula ")) {
            out.push_str(line);
            out.push('\n');
        }
        for line in values.lines().filter(|l| !head(l)) {
            out.push_str(line);
            out.push('\n');
        }
    }
    out
}

#[test]
fn a_board_loaded_from_its_fills_views_as_the_board() {
    let mut said: BTreeMap<&str, usize> = BTreeMap::new();
    for seed in 1..=30u64 {
        let mut r = Rng::new(seed ^ 0x7200);
        let rows = board_rows(&mut r);
        let mut m = load(&rows, &format!("seed {seed}"));
        for frame in 0..=3 {
            let what = format!("seed {seed}, frame {frame}\n{rows}");
            let saved = fills(&m);
            assert!(!saved.contains("(text "), "{what}");
            let sheets = saved.lines().filter(|l| l.starts_with("(sheet ")).count();
            assert_eq!(sheets, m.sheets(), "{what}: a sheet's row a record");
            for line in saved.lines() {
                let mut words = line.split(' ');
                let (head, _) = (words.next().unwrap_or(""), words.next());
                let over = words.next().is_some_and(|a| a.contains(':'));
                let many = words.nth(1).is_some();
                let kind = match (head, over, many) {
                    ("(value", true, true) => "values in their order",
                    ("(value", true, false) => "a value over a range",
                    ("(style", true, _) => "a format over a range",
                    ("(cell", true, _) => "a value cell's range",
                    _ => "the rest",
                };
                *said.entry(kind).or_default() += 1;
            }
            let mut again = load(&saved, &format!("{what}'s fills"));
            assert_eq!(save(&again), save(&m), "{what}");
            assert_eq!(fills(&again), saved, "{what}");
            let before = load(&as_it_was(&m), &format!("{what} as it was"));
            assert_eq!(save(&before), save(&m), "{what}: as it was");
            assert_eq!(fills(&before), saved, "{what}: as it was");
            if m.frame() > 0 {
                again
                    .resume_at(m.frame())
                    .unwrap_or_else(|e| panic!("{what}: {}", e.text));
                assert!(m.step(0).done && again.step(0).done);
                assert_eq!(save(&again), save(&m), "{what}, stepped");
            } else {
                assert!(m.step(0).done);
            }
            if let Some(write) = board_write(&mut r) {
                m.write(&write)
                    .unwrap_or_else(|e| panic!("{what}: {write}: {}", e.refusal.text));
            }
        }
    }
    assert!(
        said["values in their order"] > 100
            && said["a value over a range"] > 100
            && said["a format over a range"] > 100
            && said["a value cell's range"] > 100,
        "{said:?}: too few for the law to hold over"
    );
}

// ---- 17. functions at expand time ----------------------------------------

/// A body of the expand-time arithmetic over the parameters `a` and `b`,
/// whole numbers below ten, and a choice by a comparison, at most `depth` deep.
fn function_body(r: &mut Rng, depth: u32) -> String {
    if depth == 0 || r.below(3) == 0 {
        return match r.below(3) {
            0 => "a".to_string(),
            1 => "b".to_string(),
            _ => r.below(10).to_string(),
        };
    }
    match r.below(4) {
        0 => format!(
            "(+expand {} {})",
            function_body(r, depth - 1),
            function_body(r, depth - 1)
        ),
        1 => format!(
            "(-expand {} {})",
            function_body(r, depth - 1),
            function_body(r, depth - 1)
        ),
        2 => format!(
            "(*expand {} {})",
            function_body(r, depth - 1),
            function_body(r, depth - 1)
        ),
        _ => format!(
            "(quote-if (<expand {} {}) {} {})",
            function_body(r, depth - 1),
            function_body(r, depth - 1),
            function_body(r, depth - 1),
            function_body(r, depth - 1)
        ),
    }
}

/// The one row an expansion writes, its begins flattened, or the refusal.
fn one_row(program: &str) -> Result<String, String> {
    let (text, _) = expand_text(program, PRELUDE, true).map_err(|e| e.text)?;
    let rows: Vec<String> = text
        .lines()
        .filter(|l| !l.trim().is_empty() && l.trim() != "(begin)")
        .map(|l| l.trim().to_string())
        .collect();
    Ok(rows.join("\n"))
}

#[test]
fn a_function_s_call_computes_one_value_wherever_it_stands() {
    let mut held = 0;
    for seed in 1..=4u64 {
        let mut r = Rng::new(seed);
        for case in 0..30 {
            let body = function_body(&mut r, 3);
            let (x, y) = (r.below(20), r.below(20));
            let def = format!("(defexpand (f a b) {body})\r\n");
            let what = format!("seed {seed} case {case}: {def}(f {x} {y})");
            let top = one_row(&format!("{def}(cell \"S\" \"A1\" (f {x} {y}))"))
                .unwrap_or_else(|e| panic!("{what}: refused at the top: {e}"));
            let in_template = one_row(&format!(
                "{def}(defmacro (m) (cell \"S\" \"A1\" (f {x} {y})))\r\n(m)"
            ));
            let in_primitive =
                one_row(&format!("{def}(cell \"S\" \"A1\" (+expand (f {x} {y}) 0))"));
            let handed_in = one_row(&format!(
                "{def}(defmacro (hold v) (cell \"S\" \"A1\" (+expand v 0)))\r\n(hold (f {x} {y}))"
            ));
            assert_eq!(in_template.as_ref(), Ok(&top), "{what}: in a template");
            assert_eq!(
                in_primitive.as_ref(),
                Ok(&top),
                "{what}: in a primitive's argument"
            );
            assert_eq!(
                handed_in.as_ref(),
                Ok(&top),
                "{what}: handed in by a parameter"
            );
            let program = format!("{def}(cell \"S\" \"A1\" (f {x} {y}))");
            let once = expand_text(&program, PRELUDE, true).unwrap();
            let twice = expand_text(&program, PRELUDE, true).unwrap();
            assert_eq!(once, twice, "{what}: expanded twice");
            held += 1;
        }
    }
    assert_eq!(held, 120);
    let g = "(defexpand (f a b) (+expand a b))\r\n(defexpand (g a b) (*expand a b))\r\n";
    let forward = one_row(&format!(
        "{g}(begin (cell \"S\" \"A1\" (f 1 2)) (cell \"S\" \"A2\" (g 3 4)))"
    ))
    .unwrap();
    let backward = one_row(&format!(
        "{g}(begin (cell \"S\" \"A2\" (g 3 4)) (cell \"S\" \"A1\" (f 1 2)))"
    ))
    .unwrap();
    for row in ["(cell \"S\" \"A1\" 3)", "(cell \"S\" \"A2\" 12)"] {
        assert!(forward.contains(row), "{forward}");
        assert!(backward.contains(row), "{backward}");
    }
}

// ---- 18. a grid of spills -----------------------------------------------------

/// The sheet of a grid of spills (KERNEL.55).
const SPILLS: &str = "P";

/// The anchors of a grid of spills, each a dynamic formula at its place whose
/// answer spills down or across by what it reads, the threshold in `D1` and the
/// values in `F1:F8`: grows, shrinks, gives way to one value, and its boxes
/// never meet, but where a write puts another text at an anchor.
const ANCHORS: &[(&str, &str)] = &[
    ("A1", "=FILTER(F1:F8,F1:F8<=D1)"),
    ("H1", "=TRANSPOSE(FILTER(F1:F8,F1:F8>D1))"),
    ("A12", "=SORT(F1:F8)"),
    ("B12", "=F1:F4*D1"),
    ("C12", "=UNIQUE(F1:F8)"),
    ("D12", "=IF(D1>4,SEQUENCE(3),D1)"),
    ("E12", "=TAKE(SORT(F1:F8,1,-1),3)"),
    ("H3", "=FILTER(F1:F8,F1:F8=D1,\"none\")"),
];

/// The readers of a grid of spills, down column R, past every box: a spill
/// read through `#`, a cell one laid by its address, and its cells' twins.
const READERS: &[&str] = &[
    "=SUM(A1#)",
    "=ROWS(A1#)",
    "=COLUMNS(H1#)",
    "=A3*10",
    "=I1+1",
    "=SUM(P.last!A1:A8)",
    "=COUNT(H1:O1)",
    "=A14",
    "=SUM(C12#)",
    "=P.last!B13",
    "=SUM(P.last!H1:O1)",
    "=H4",
];

/// The legacy array formulas of a grid of spills (KERNEL.55's fifth slice,
/// its fourth part), right of every spill's box: each over the block its
/// `spill` row fixes, its cells' values said as a save says them, a column
/// with `#N/A` past its answer, a row repeated down, one value everywhere; and
/// one of its cell alone.
const BLOCKS: &[(&str, &str, &str)] = &[
    ("T1", "=F1:F4*D1", "T1:T5"),
    ("U1", "=TRANSPOSE(F1:F3)", "U1:W2"),
    ("U4", "=SUM(F1:F8)", "U4:V5"),
    ("T7", "=SUM(F1:F8*F1:F8)", "T7"),
];

/// The readers of the blocks, down column X: by a range, a cell, `A1#`,
/// `ISFORMULA` and `FORMULATEXT`.
const BLOCK_READERS: &[&str] = &[
    "=SUM(T1:T4)",
    "=ISNA(T5)",
    "=ROWS(T1#)",
    "=ISFORMULA(V2)",
    "=FORMULATEXT(W2)",
    "=SUM(U4#)",
    "=T7+V1",
];

/// A grid of spills: the threshold, the values, most of the anchors and
/// readers, and in some grids a value cell standing where a spill may grow;
/// and most of the legacy array formulas and their readers.
fn spill_rows(r: &mut Rng) -> String {
    let mut out = format!("(sheet \"{SPILLS}\" visible)\n");
    out.push_str(&format!("(cell \"{SPILLS}\" \"D1\" {})\n", r.below(9)));
    for row in 1..=8 {
        out.push_str(&format!("(cell \"{SPILLS}\" \"F{row}\" {})\n", r.below(9)));
    }
    for (addr, text) in ANCHORS {
        if r.below(5) != 0 {
            out.push_str(&format!(
                "(formula \"{SPILLS}\" \"{addr}\" {} dynamic)\n",
                quoted(text)
            ));
        }
    }
    for (row, text) in READERS.iter().enumerate() {
        if r.below(4) != 0 {
            out.push_str(&format!(
                "(formula \"{SPILLS}\" \"R{}\" {})\n",
                row + 1,
                quoted(text)
            ));
        }
    }
    if r.below(3) == 0 {
        let at = r.pick(&["A6", "L1", "A17", "C15", "H7"]);
        out.push_str(&format!("(cell \"{SPILLS}\" \"{at}\" 1)\n"));
    }
    for (addr, text, block) in BLOCKS {
        if r.below(5) == 0 {
            continue;
        }
        out.push_str(&format!(
            "(formula \"{SPILLS}\" \"{addr}\" {} array)\n",
            quoted(text)
        ));
        let b = parse_a1_range(block).expect("a block");
        if b.cells() == 1 {
            continue;
        }
        out.push_str(&format!("(spill \"{SPILLS}\" \"{addr}\" \"{block}\")\n"));
        let row = |top: u32, left: u32, bottom: u32, right: u32| {
            let at = A1Range {
                top,
                left,
                bottom,
                right,
            };
            format!("(value \"{SPILLS}\" \"{}\" 0)\n", at.text())
        };
        if b.right > b.left {
            out.push_str(&row(b.top, b.left + 1, b.top, b.right));
        }
        if b.bottom > b.top {
            out.push_str(&row(b.top + 1, b.left, b.bottom, b.right));
        }
    }
    for (row, text) in BLOCK_READERS.iter().enumerate() {
        if r.below(4) != 0 {
            out.push_str(&format!(
                "(formula \"{SPILLS}\" \"X{}\" {})\n",
                row + 1,
                quoted(text)
            ));
        }
    }
    out
}

/// The writes before a frame of a grid of spills: the threshold and the
/// values most often, which move the spills; now and then a value written
/// into a box, which blocks its spill, and an anchor written another text,
/// one value or a number; and a block's anchor written another legacy array
/// formula, which keeps its block, or the whole of a block written, which
/// gives it up (KERNEL.55's fifth slice, its fourth part).
fn spill_writes(r: &mut Rng) -> Vec<String> {
    let mut out = Vec::new();
    for _ in 0..1 + r.below(2) {
        let row = match r.below(22) {
            20 => {
                let (at, _, _) = r.pick(&BLOCKS[..3]);
                let text = r.pick(&["=F1:F4*2", "=TRANSPOSE(F2:F4)", "=F1:F8"]);
                format!("(formula \"{SPILLS}\" \"{at}\" {} array)", quoted(text))
            }
            21 => {
                let (_, _, block) = r.pick(&BLOCKS[..3]);
                format!("(cell \"{SPILLS}\" \"{block}\" {})", r.below(9))
            }
            0..=9 => format!("(cell \"{SPILLS}\" \"D1\" {})", r.below(9)),
            10..=15 => format!("(cell \"{SPILLS}\" \"F{}\" {})", 1 + r.below(8), r.below(9)),
            16 => format!(
                "(cell \"{SPILLS}\" \"{}\" {})",
                r.pick(&["A5", "K1", "A16", "D13"]),
                r.below(9)
            ),
            17 => {
                let (at, _) = r.pick(ANCHORS);
                let (_, text) = r.pick(ANCHORS);
                format!("(formula \"{SPILLS}\" \"{at}\" {} dynamic)", quoted(text))
            }
            18 => {
                let (at, _) = r.pick(ANCHORS);
                let text = r.pick(&["=SEQUENCE(2)", "=SEQUENCE(1,3)", "=D1*2"]);
                format!("(formula \"{SPILLS}\" \"{at}\" {} dynamic)", quoted(text))
            }
            _ => {
                let (at, _) = r.pick(ANCHORS);
                format!("(cell \"{SPILLS}\" \"{at}\" {})", r.below(9))
            }
        };
        out.push(row);
    }
    out
}

/// What `Calc` computes over a grid of spills as a frame begins: each cell's
/// value, spelled, and the sheet's spills.
type FromCalc = (Vec<(CellId, String)>, Vec<(CellId, A1Range)>);

#[test]
fn a_grid_of_spills_saved_at_rest_loads_as_it_was() {
    // Law 18 (KERNEL.55, its fifth slice's third part): at rest, before the
    // first frame and after each, the grid's view and its fills load as a
    // grid whose view is the view and whose fills are the fills; and each so
    // loaded, resumed and written as the grid is written, stepped once is the
    // grid stepped once more. And every frame is `Calc` over the grid as the
    // frame began, twins as sheets, at every cell it computes and at its
    // spills, where the last frame left no twin a reason, as law 14 holds a
    // frame: a write that shrinks a spill's box among them.
    let (mut spills, mut laid, mut blocked, mut moved, mut followed) = (0, 0, 0, 0, 0);
    let (mut by_calc, mut blocks) = (0, 0);
    let lib = library::language();
    for seed in 1..=60u64 {
        let mut r = Rng::new(seed ^ 0x5518);
        let rows = spill_rows(&mut r);
        let mut m = load(&rows, &format!("spills seed {seed}"));
        let mut followers: Vec<(&str, Machine)> = Vec::new();
        let mut extents_before: BTreeSet<String> = BTreeSet::new();
        for frame in 0..=6 {
            let what = format!("spills seed {seed}, frame {frame}\n{rows}");
            if frame > 0 {
                let reasons = formula_values(&mut m)
                    .values()
                    .any(|v| v.contains("NotComputed"));
                for w in spill_writes(&mut r) {
                    m.write(&w)
                        .unwrap_or_else(|e| panic!("{what}: {w}: {}", e.refusal.text));
                    for (how, f) in followers.iter_mut() {
                        f.write(&w)
                            .unwrap_or_else(|e| panic!("{what}: {how}: {w}: {}", e.refusal.text));
                    }
                }
                let book = m.workbook();
                let calc = Calc::run(&book, &lib);
                let want: Option<FromCalc> = (!reasons).then(|| {
                    let cells = calc
                        .cells()
                        .into_iter()
                        .filter(|id| id.0 == 0)
                        .map(|id| (id, format!("{:?}", calc.computed(id).expect("computed"))))
                        .collect();
                    (cells, Values::spills(&calc, 0))
                });
                drop(calc);
                assert!(m.step(0).done);
                if let Some((cells, spilt)) = want {
                    for (id, want) in &cells {
                        let got = format!("{:?}", Values::computed(&m, *id).expect("computed"));
                        assert_eq!(&got, want, "{what}: {id:?} against Calc");
                    }
                    assert_eq!(
                        Values::spills(&m, 0),
                        spilt,
                        "{what}: the spills against Calc"
                    );
                    by_calc += 1;
                }
                for (how, f) in followers.iter_mut() {
                    assert!(f.step(0).done);
                    assert_eq!(f.frame(), m.frame(), "{what}: resumed from its {how}");
                    assert_eq!(save(f), save(&m), "{what}: resumed from its {how}, stepped");
                    followed += 1;
                }
            }
            // The twin's window and extent, as the machine keeps them, its
            // walk's in the grid lent: a spill's emptied cell on its edge
            // makes it again.
            let book = m.workbook();
            let twin = format!("{SPILLS}.last");
            let w = window_of(&book, &twin, None).expect("the twin");
            assert_eq!(
                header(&record(&m, "grid", &twin, None)),
                header(&view_text(&book, &w)),
                "{what}: the twin's window and extent"
            );
            let saved = save(&m);
            let again = load(&saved, &format!("{what}'s view"));
            assert_eq!(save(&again), saved, "{what}: its view loaded");
            let filled = fills(&m);
            let from_fills = load(&filled, &format!("{what}'s fills"));
            assert_eq!(save(&from_fills), saved, "{what}: its fills loaded");
            assert_eq!(fills(&from_fills), filled, "{what}: its fills again");
            let extents: BTreeSet<String> = filled
                .lines()
                .filter(|l| l.starts_with("(spill "))
                .map(str::to_string)
                .collect();
            spills += extents.len();
            blocks += extents
                .iter()
                .filter(|l| {
                    BLOCKS
                        .iter()
                        .any(|(a, ..)| l.contains(&format!("\"{a}\" ")))
                })
                .count();
            laid += extents
                .iter()
                .filter_map(|l| parse_a1_range(l.rsplit('"').nth(1)?))
                .map(|e| e.cells() - 1)
                .sum::<u64>();
            blocked += saved.matches("#SPILL!").count();
            moved += extents.symmetric_difference(&extents_before).count();
            extents_before = extents;
            followers = [("view", saved), ("fills", filled)]
                .into_iter()
                .map(|(how, text)| {
                    let mut f = load(&text, &format!("{what}'s {how}"));
                    f.resume_at(m.frame())
                        .unwrap_or_else(|e| panic!("{what}: {how}: {}", e.text));
                    (how, f)
                })
                .collect();
        }
    }
    // Measured 2026-11-19: 1,603 `spill` rows in the saves, over 5,882 cells
    // laid; 164 anchors blocked; 965 extents moved from frame to frame; every
    // one of the 360 frames held to Calc, no twin holding a reason. Measured
    // again the same day, the grids holding legacy array formulas over blocks
    // (the fifth slice's fourth part): 2,611 `spill` rows, 960 of them blocks',
    // over 9,865 cells laid; 88 anchors blocked; 1,064 extents moved; every one
    // of the 360 frames held to Calc.
    assert!(
        spills > 800
            && laid > 2000
            && blocked > 60
            && moved > 400
            && followed == 60 * 6 * 2
            && by_calc > 200
            && blocks > 400,
        "{spills} spill rows, {blocks} of blocks, {laid} cells laid, {blocked} blocked, \
         {moved} extents moved, {followed} frames followed and {by_calc} held to Calc: too few \
         for the law to hold over"
    );
}

// ---- 19. a defined name that names cells ----------------------------------------

/// One of law 19's names.
struct Name {
    /// How a formula reads it: `Rate`, `F!Mine`.
    read: &'static str,
    /// Its `name` row's own name.
    row: &'static str,
    /// The texts every `$` holds on a sheet they name, which the machine
    /// reads as the reference (KERNEL.78).
    held: &'static [&'static str],
    /// The texts it leaves to the evaluator, each beside the address that
    /// reads what the name reads from a cell of `F`.
    left: &'static [(&'static str, &'static str)],
}

/// Law 19's names. The texts left to the evaluator are a formula, a
/// reference that lacks a `$`, read where it is written, and one naming no
/// sheet, its reader's own. `Mine` is `F`'s own name read bare, which the
/// evaluator finds by its sheet: no row of its own, `F!Mine`'s.
const NAMES: &[Name] = &[
    Name {
        read: "Rate",
        row: "Rate",
        held: &["V!$A$1", "V!$B$3", "V!$A$5"],
        left: &[
            ("V!$A$1*2", "(V!$A$1*2)"),
            ("V!A2", "V!$A$2"),
            ("$A$3", "$A$3"),
        ],
    },
    Name {
        read: "Box",
        row: "Box",
        held: &["V!$A$1:$B$5", "V!$C$1:$D$5", "V!$A$2:$B$6"],
        left: &[("V!A1:B5", "V!$A$1:$B$5")],
    },
    Name {
        read: "Keys",
        row: "Keys",
        held: &["V!$A$1:$A$5", "V!$A:$A"],
        left: &[],
    },
    Name {
        read: "Vals",
        row: "Vals",
        held: &["V!$B$1:$B$5", "V!$B:$B"],
        left: &[],
    },
    Name {
        read: "Col",
        row: "Col",
        held: &["V!$C:$D", "V!$2:$3", "V!$A$1:$B$5"],
        left: &[("V!C:D", "V!$C:$D")],
    },
    Name {
        read: "Prev",
        row: "Prev",
        held: &["F.last!$C$1", "F.last!$D$2", "V.last!$B$2"],
        left: &[],
    },
    Name {
        read: "Deep",
        row: "Deep",
        held: &["K!$A$1", "K!$A$2"],
        left: &[("K!$A$1+K!$A$2", "(K!$A$1+K!$A$2)")],
    },
    Name {
        read: "F!Mine",
        row: "F!Mine",
        held: &["V!$B$2", "V!$A$4"],
        left: &[],
    },
    Name {
        read: "Mine",
        row: "F!Mine",
        held: &[],
        left: &[],
    },
];

/// A band's formula at its first cell, in row `top`, as a template: each
/// read of a name in braces, `{Rate}`, where the grid of names writes the
/// name and its twin the address. The names stand where a value is computed:
/// an operator's side, a call's argument, a choice's test, which a part
/// every `$` holds compares at the frame's start, a range a call folds,
/// counts, picks from and searches; beside the cells of the value sheet
/// around the band's own, the last frame's, and the cell above. A grid whose
/// every name is cells reads `F`'s own name with its sheet before it; one of
/// both kinds reads it bare too.
fn named_expr(r: &mut Rng, top: usize, depth: u32, mixed: bool) -> String {
    if depth >= 2 || r.below(3) == 0 {
        return match r.below(if mixed { 9 } else { 8 }) {
            0 => format!("V!{}{top}", r.pick(&["A", "B", "C"])),
            1 => format!("F.last!{}{top}", r.pick(&["C", "D", "E"])),
            2 if top > 1 => format!("C{}", top - 1),
            3 => "{Rate}".to_string(),
            4 => "{Prev}".to_string(),
            5 => "{Deep}".to_string(),
            6 => "{F!Mine}".to_string(),
            8 => "{Mine}".to_string(),
            _ => r.below(10).to_string(),
        };
    }
    let e = |r: &mut Rng| named_expr(r, top, depth + 1, mixed);
    match r.below(9) {
        0 => format!("{}+{}", e(r), e(r)),
        1 => format!("{}*{}", e(r), e(r)),
        2 => format!("IF({{Rate}}>{},{},{})", r.below(5), e(r), e(r)),
        3 => format!("MOD({},7)", e(r)),
        4 => format!("MAX({},SUM({{Box}}))", e(r)),
        5 => format!("XLOOKUP({},{{Keys}},{{Vals}},-1)", e(r)),
        6 => format!("COUNTIF({{Col}},{})", e(r)),
        7 => format!("INDEX({{Box}},MOD({},5)+1,2)", e(r)),
        _ => format!("SUM({{Col}})+{}", e(r)),
    }
}

/// A template written out: each read of a name as the name, for the grid of
/// names, or as the address its `name` row's text now reads, for the twin.
fn spelled(template: &str, addresses: Option<&BTreeMap<&str, (String, String)>>) -> String {
    let (mut out, mut rest) = (String::new(), template);
    while let Some(open) = rest.find('{') {
        let close = open + rest[open..].find('}').expect("a closing brace");
        let read = &rest[open + 1..close];
        out.push_str(&rest[..open]);
        match addresses {
            None => out.push_str(read),
            Some(now) => {
                let row = NAMES
                    .iter()
                    .find(|n| n.read == read)
                    .map(|n| n.row)
                    .expect("a name of the law's");
                out.push_str(&now[row].1);
            }
        }
        rest = &rest[close + 1..];
    }
    out.push_str(rest);
    out
}

/// A band's `formula` row, its text its template written out with a term of
/// its own, so that no two bands are one text in either grid.
fn band_row(
    band: &(String, String, usize),
    addresses: Option<&BTreeMap<&str, (String, String)>>,
) -> String {
    let (range, template, n) = band;
    format!(
        "(formula \"F\" \"{range}\" \"=({})+0*{n}\")",
        spelled(template, addresses)
    )
}

/// A text for a name, and the address that reads what it reads: one of the
/// texts every `$` holds, or, in a grid of both kinds, now and then one of
/// those the machine leaves to the evaluator.
fn name_text(r: &mut Rng, held: &[&str], left: &[(&str, &str)], mixed: bool) -> (String, String) {
    if mixed && !left.is_empty() && r.below(2) == 0 {
        let (text, address) = r.pick(left);
        return (text.to_string(), address.to_string());
    }
    let text = r.pick(held);
    (text.to_string(), text.to_string())
}

/// A census less each shape's text, the R1C1 text between a row's fifth and
/// sixth quotes: what two grids alike but for how their formulas are written
/// print alike. For texts and sheets that hold no quote, as the law's are.
fn but_texts(census: &str) -> String {
    census
        .lines()
        .map(|line| {
            if !line.starts_with("(shape ") {
                return format!("{line}\n");
            }
            let quotes: Vec<usize> = line.match_indices('"').map(|(at, _)| at).collect();
            format!("{}{}\n", &line[..quotes[4]], &line[quotes[5] + 1..])
        })
        .collect()
}

#[test]
fn a_name_that_names_cells_computes_what_its_address_computes() {
    let (mut frames, mut renamed, mut replaced) = (0, 0, 0);
    let (mut planned, mut every_frame, mut turned) = (0, 0, 0);
    for seed in 1..=40u64 {
        let mut r = Rng::new(seed);
        // Every other grid holds names of both kinds.
        let mixed = seed % 2 == 0;
        let rows = 6 + r.below(12);
        let mut now: BTreeMap<&str, (String, String)> = BTreeMap::new();
        for name in NAMES.iter().filter(|n| !n.held.is_empty()) {
            now.insert(name.row, name_text(&mut r, name.held, name.left, mixed));
        }
        let mut common =
            String::from("(sheet \"F\" visible)\n(sheet \"V\" visible)\n(sheet \"K\" visible)\n");
        for row in 1..=5 {
            common.push_str(&format!("(cell \"F\" \"A{row}\" {})\n", r.below(10)));
        }
        for row in 1..=rows + 2 {
            for col in VALUES {
                if r.below(4) != 0 {
                    common.push_str(&format!("(cell \"V\" \"{col}{row}\" {})\n", r.below(10)));
                }
            }
        }
        common.push_str("(formula \"K\" \"A1\" \"=SUM(V!$A$1:$B$2)\")\n");
        common.push_str("(formula \"K\" \"A2\" \"=V!$A$1*2+V!B3\")\n");
        // The bands of `F`, each a fill of up to six rows: its range, its
        // template and the term that makes its text its own.
        let mut bands: Vec<(String, String, usize)> = Vec::new();
        let (mut top, mut terms) = (1, 0);
        while top <= rows {
            let bottom = (top + r.below(6)).min(rows);
            terms += 1;
            bands.push((
                format!("C{top}:H{bottom}"),
                named_expr(&mut r, top, 0, mixed),
                terms,
            ));
            top = bottom + 1;
        }
        let rows_of = |addresses: Option<&BTreeMap<&str, (String, String)>>| {
            let mut out = common.clone();
            if addresses.is_none() {
                for (row, (text, _)) in &now {
                    out.push_str(&format!("(name \"{row}\" \"{text}\")\n"));
                }
            }
            for band in &bands {
                out.push_str(&band_row(band, addresses));
                out.push('\n');
            }
            out
        };
        let grid = rows_of(None);
        let mut named = load(&grid, &format!("seed {seed}, by names"));
        let mut addressed = load(&rows_of(Some(&now)), &format!("seed {seed}, by addresses"));
        for frame in 1..=6 {
            assert!(named.step(0).done && addressed.step(0).done);
            frames += 1;
            let when = format!("seed {seed}, frame {frame}\n{grid}");
            assert_eq!(values(&named), values(&addressed), "{when}");
            let census = named.census();
            if mixed {
                if census.contains("(every-frame name)") {
                    every_frame += 1;
                }
            } else {
                // Every name cells: the plan is the addresses' but for the
                // texts, and no shape is every frame's for a name.
                assert_eq!(but_texts(&census), but_texts(&addressed.census()), "{when}");
                assert!(!census.contains("(every-frame name)"), "{when}\n{census}");
                planned += 1;
            }
            for _ in 0..1 + r.below(3) {
                let write_both = |named: &mut Machine, addressed: &mut Machine, write: &str| {
                    for (m, how) in [(&mut *named, "by names"), (&mut *addressed, "by addresses")] {
                        m.write(write).unwrap_or_else(|e| {
                            panic!("{when}: {how}: {write}: {}", e.refusal.text)
                        });
                    }
                };
                match r.below(7) {
                    // A value written, a name's cell often among them.
                    0 | 1 => {
                        let cell = format!("{}{}", r.pick(VALUES), 1 + r.below(rows + 2));
                        let write = format!("(cell \"V\" \"{cell}\" {})", r.below(10));
                        write_both(&mut named, &mut addressed, &write);
                    }
                    2 => {
                        let write = format!("(cell \"F\" \"A{}\" {})", 1 + r.below(5), r.below(10));
                        write_both(&mut named, &mut addressed, &write);
                    }
                    // A rectangle of values emptied (KERNEL.46).
                    3 => {
                        let (top, left) = (1 + r.below(rows + 1), r.below(VALUES.len() - 1));
                        let write = format!(
                            "(empty \"V\" \"{}{top}:{}{}\")",
                            VALUES[left],
                            VALUES[left + 1],
                            top + r.below(2)
                        );
                        write_both(&mut named, &mut addressed, &write);
                    }
                    // A band written over with another formula.
                    4 => {
                        let k = r.below(bands.len());
                        let first: usize = bands[k].0[1..bands[k].0.find(':').expect("a range")]
                            .parse()
                            .expect("a row");
                        terms += 1;
                        bands[k].1 = named_expr(&mut r, first, 0, mixed);
                        bands[k].2 = terms;
                        named
                            .write(&band_row(&bands[k], None))
                            .unwrap_or_else(|e| panic!("{when}: a band: {}", e.refusal.text));
                        addressed
                            .write(&band_row(&bands[k], Some(&now)))
                            .unwrap_or_else(|e| panic!("{when}: a band: {}", e.refusal.text));
                        replaced += 1;
                    }
                    // A name written again: the grid of names takes its
                    // `name` row alone; its twin, each band that reads it
                    // written again with the address it now reads.
                    _ => {
                        let rows: Vec<&Name> =
                            NAMES.iter().filter(|n| !n.held.is_empty()).collect();
                        let name = *r.pick(&rows);
                        let row = name.row;
                        let before = now[row].clone();
                        let after = name_text(&mut r, name.held, name.left, mixed);
                        if (before.0 == before.1) != (after.0 == after.1) {
                            turned += 1;
                        }
                        now.insert(row, after.clone());
                        named
                            .write(&format!("(name \"{row}\" \"{}\")", after.0))
                            .unwrap_or_else(|e| panic!("{when}: {row}: {}", e.refusal.text));
                        for band in &bands {
                            let reads = NAMES.iter().any(|n| {
                                n.row == row && band.1.contains(&format!("{{{}}}", n.read))
                            });
                            if reads {
                                addressed
                                    .write(&band_row(band, Some(&now)))
                                    .unwrap_or_else(|e| {
                                        panic!("{when}: {row}'s band: {}", e.refusal.text)
                                    });
                            }
                        }
                        renamed += 1;
                    }
                }
            }
        }
    }
    // Measured 2026-12-23: 240 frames, the 120 of the grids whose every name
    // is cells planned as their addresses; 144 names written again, 26 of
    // them between cells and another text; 56 bands written over; and 110
    // of the other grids' 120 frames holding a name left to the evaluator.
    assert!(
        frames == 240
            && planned == 120
            && renamed > 120
            && replaced > 45
            && every_frame > 90
            && turned > 20,
        "{frames} frames, {planned} of them planned as their addresses, {renamed} names written \
         again, {turned} of them between cells and another text, {replaced} bands written over \
         and {every_frame} frames with a name left to the evaluator: too few for the law to hold \
         over"
    );
}
