//! The cases the add-in's comparison is held to (`AXM.11`): pairs of small
//! workbooks made here by rule, each written as a package, and the
//! repository's own two pairs of the ledger beside them, read by the reader
//! and compared by `diff.rs`, and kept in `scripts/reflect/diff_cases.txt`
//! as what the reader read of both and what the comparison answered, with
//! rows and columns looked for and by address.
//!
//! `src/VLA_Diff.bas` and `src/VLA_Align.bas` are the same comparison in
//! VBA, for the add-in, where no door can be started. `VLA_Tests_Diff.bas`
//! reads the file, hands the VBA what the reader read and holds its answer
//! to the one written here, line for line, so that a change to either
//! comparison that the other lacks fails on one side: here until the file
//! is written again, there until the VBA follows.
//!
//! The file is this module's writing and never a hand's. `FRAZARO_BLESS=1`
//! writes it again; without it the test holds the file to the rule.
//! `FRAZARO_DIFF_CASES=<n>` with `FRAZARO_DIFF_CASES_OUT=<file>` writes `n`
//! times as many generated cases to a file of one's own, for a longer run of
//! the VBA than the repository keeps: 140 is some eight thousand cases.
//!
//! One case in the file:
//!
//! ```text
//! case <number> <title>
//! book old
//! sheet <state> <cells> <name>
//! c <row> <column> <kind> <text> <bits> <formula>
//! name <key> <refers to>
//! table <name> <place>
//! book new
//! ...
//! rows <count> <the counts>
//! <a row of the answer>
//! by-address <count> <the counts>
//! <a row of the answer>
//! ```
//!
//! Fields are parted by a tab. A cell's kind is `n` a number, `t` a text,
//! `b` a truth value, `e` an error, `d` a date, `u` a number no float reads
//! and `-` a formula with no saved value; its bits are a number's sixteen
//! hexadecimal digits, so that no reader of the file has to read a decimal
//! as the reader did; its formula begins with `=`, or is `-`. Every text is
//! plain ASCII: a character outside it, a backslash and a control character
//! are `\uXXXX`, a UTF-16 unit each.

use std::collections::BTreeMap;
use std::fmt::Write as _;

use super::align;
use super::diff::{self, Change, ChangeSink, DiffStats};
use super::{open, sheet_prefix, Row, Sink, Source, Value, Visibility};
use crate::sheet::{cell_ref, column_letters, parse_a1_range, zip};

// ---------------------------------------------------------------------
//  A workbook to write
// ---------------------------------------------------------------------

#[derive(Clone, Debug, PartialEq)]
enum Held {
    Number(String),
    Text(String),
    Bool(bool),
    Error(String),
    Date(String),
}

/// A cell to write: a value, a formula without its `=`, or both.
#[derive(Clone, Debug, Default, PartialEq)]
struct Cell {
    value: Option<Held>,
    formula: Option<String>,
}

#[derive(Clone, Debug)]
struct Sheet {
    name: String,
    state: Visibility,
    cells: BTreeMap<(u32, u32), Cell>,
    /// A Table's name and its range.
    table: Option<(String, String)>,
}

#[derive(Clone, Debug, Default)]
struct Book {
    sheets: Vec<Sheet>,
    /// A name, the sheet it belongs to where it is one sheet's, and what it
    /// refers to.
    names: Vec<(String, Option<usize>, String)>,
}

fn number(x: f64) -> Cell {
    Cell {
        value: Some(Held::Number(format!("{x}"))),
        formula: None,
    }
}

fn text(s: &str) -> Cell {
    Cell {
        value: Some(Held::Text(s.to_string())),
        formula: None,
    }
}

fn formula(f: &str, value: Option<Held>) -> Cell {
    Cell {
        value,
        formula: Some(f.to_string()),
    }
}

fn sheet(name: &str, cells: BTreeMap<(u32, u32), Cell>) -> Sheet {
    Sheet {
        name: name.to_string(),
        state: Visibility::Visible,
        cells,
        table: None,
    }
}

fn xml(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

fn cell_xml(row: u32, column: u32, cell: &Cell) -> String {
    let at = cell_ref(row, column);
    let f = cell
        .formula
        .as_ref()
        .map(|f| format!("<f>{}</f>", xml(f)))
        .unwrap_or_default();
    match &cell.value {
        None => format!("<c r=\"{at}\">{f}</c>"),
        Some(Held::Number(n)) => format!("<c r=\"{at}\">{f}<v>{n}</v></c>"),
        Some(Held::Text(t)) if cell.formula.is_some() => {
            format!("<c r=\"{at}\" t=\"str\">{f}<v>{}</v></c>", xml(t))
        }
        Some(Held::Text(t)) => format!(
            "<c r=\"{at}\" t=\"inlineStr\"><is><t xml:space=\"preserve\">{}</t></is></c>",
            xml(t)
        ),
        Some(Held::Bool(b)) => format!("<c r=\"{at}\" t=\"b\">{f}<v>{}</v></c>", u8::from(*b)),
        Some(Held::Error(e)) => format!("<c r=\"{at}\" t=\"e\">{f}<v>{}</v></c>", xml(e)),
        Some(Held::Date(d)) => format!("<c r=\"{at}\" t=\"d\">{f}<v>{d}</v></c>"),
    }
}

/// The workbook as a package, each part stored.
fn package(book: &Book) -> Vec<u8> {
    const NS: &str = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let mut sheets = String::new();
    let mut rels = String::new();
    let mut parts: Vec<(String, String)> = Vec::new();
    let mut tables = 0;
    for (i, s) in book.sheets.iter().enumerate() {
        let n = i + 1;
        let state = match s.state {
            Visibility::Visible => "",
            Visibility::Hidden => " state=\"hidden\"",
            Visibility::VeryHidden => " state=\"veryHidden\"",
        };
        let _ = write!(
            sheets,
            "<sheet name=\"{}\" sheetId=\"{n}\"{state} r:id=\"rId{n}\"/>",
            xml(&s.name)
        );
        let _ = write!(
            rels,
            "<Relationship Id=\"rId{n}\" Type=\"{REL}/worksheet\" Target=\"worksheets/sheet{n}.xml\"/>"
        );
        let mut data = String::new();
        let mut open_row = 0;
        for (&(row, column), cell) in &s.cells {
            if row != open_row {
                if open_row != 0 {
                    data.push_str("</row>");
                }
                let _ = write!(data, "<row r=\"{row}\">");
                open_row = row;
            }
            data.push_str(&cell_xml(row, column, cell));
        }
        if open_row != 0 {
            data.push_str("</row>");
        }
        let mut part = format!("<worksheet {NS}><sheetData>{data}</sheetData>");
        if let Some((name, range)) = &s.table {
            tables += 1;
            part.push_str("<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>");
            parts.push((
                format!("xl/worksheets/_rels/sheet{n}.xml.rels"),
                format!("<Relationships><Relationship Id=\"rId1\" Type=\"{REL}/table\" Target=\"../tables/table{tables}.xml\"/></Relationships>"),
            ));
            parts.push((
                format!("xl/tables/table{tables}.xml"),
                format!("<table {NS} id=\"{tables}\" name=\"{0}\" displayName=\"{0}\" ref=\"{range}\"><tableColumns count=\"1\"><tableColumn id=\"1\" name=\"Item\"/></tableColumns></table>", xml(name)),
            ));
        }
        part.push_str("</worksheet>");
        parts.push((format!("xl/worksheets/sheet{n}.xml"), part));
    }
    let mut names = String::new();
    for (name, local, refers_to) in &book.names {
        let local = local
            .map(|i| format!(" localSheetId=\"{i}\""))
            .unwrap_or_default();
        let _ = write!(
            names,
            "<definedName name=\"{}\"{local}>{}</definedName>",
            xml(name),
            xml(refers_to)
        );
    }
    let mut all = vec![
        (
            "xl/workbook.xml".to_string(),
            format!("<workbook {NS}><sheets>{sheets}</sheets><definedNames>{names}</definedNames></workbook>"),
        ),
        (
            "xl/_rels/workbook.xml.rels".to_string(),
            format!("<Relationships>{rels}</Relationships>"),
        ),
    ];
    all.append(&mut parts);
    let all: Vec<(String, Vec<u8>)> = all.into_iter().map(|(n, t)| (n, t.into_bytes())).collect();
    zip::write_stored(&all).expect("a small package fits the format")
}

// ---------------------------------------------------------------------
//  Chance, the same on every run
// ---------------------------------------------------------------------

struct Chance(u64);

impl Chance {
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

    fn one_in(&mut self, n: usize) -> bool {
        self.below(n) == 0
    }

    fn pick<'a, T>(&mut self, of: &'a [T]) -> &'a T {
        &of[self.below(of.len())]
    }
}

// ---------------------------------------------------------------------
//  A ledger: a list whose formulas are written again where its lines stand
// ---------------------------------------------------------------------

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Kind {
    Item,
    Count,
    Price,
    Cost,
    Flag,
    Note,
    Share,
    Rated,
    Size,
    Split,
}

impl Kind {
    fn header(self) -> &'static str {
        match self {
            Kind::Item => "Item",
            Kind::Count => "Qty",
            Kind::Price => "Price",
            Kind::Cost => "Cost",
            Kind::Flag => "Stocked",
            Kind::Note => "Note",
            Kind::Share => "Share",
            Kind::Rated => "Rated",
            Kind::Size => "Size",
            Kind::Split => "Split",
        }
    }
}

#[derive(Clone, Debug)]
struct Line {
    id: usize,
    item: String,
    count: u32,
    price: f64,
    flag: bool,
    note: Option<&'static str>,
    /// A row left empty in the list.
    empty: bool,
}

const ITEMS: [&str; 14] = [
    "bolt", "nut", "gear", "cam", "belt", "pin", "shaft", "washer", "spring", "valve", "hinge",
    "clamp", "seal", "rivet",
];
const NOTES: [&str; 5] = ["ok", "check", "late", "ok", "back order"];
const PRICES: [f64; 8] = [0.1, 0.25, 1.5, 2.0, 3.3, 19.99, 120.0, 0.07];

#[derive(Clone, Debug)]
struct Ledger {
    name: String,
    top: u32,
    left: u32,
    columns: Vec<Kind>,
    lines: Vec<Line>,
    total: bool,
    next_id: usize,
    /// Lines whose formulas still name the row each stood on before: what a
    /// program leaves when it puts a row in and rewrites nothing.
    stale: Vec<(usize, u32)>,
}

impl Ledger {
    fn made(name: &str, chance: &mut Chance, lines: usize) -> Ledger {
        let mut columns = vec![Kind::Item, Kind::Count, Kind::Price, Kind::Cost];
        for extra in [
            Kind::Flag,
            Kind::Note,
            Kind::Share,
            Kind::Rated,
            Kind::Size,
            Kind::Split,
        ] {
            if chance.one_in(4) {
                let at = 1 + chance.below(columns.len());
                columns.insert(at, extra);
            }
        }
        let mut ledger = Ledger {
            name: name.to_string(),
            top: 1 + chance.below(3) as u32,
            left: 1 + chance.below(2) as u32,
            columns,
            lines: Vec::new(),
            total: !chance.one_in(4),
            next_id: 0,
            stale: Vec::new(),
        };
        for _ in 0..lines {
            let line = ledger.line(chance);
            ledger.lines.push(line);
        }
        ledger
    }

    fn line(&mut self, chance: &mut Chance) -> Line {
        self.next_id += 1;
        let item = if chance.one_in(3) {
            format!("{} {}", chance.pick(&ITEMS), self.next_id)
        } else {
            chance.pick(&ITEMS).to_string()
        };
        Line {
            id: self.next_id,
            item,
            count: 1 + chance.below(20) as u32,
            price: *chance.pick(&PRICES),
            flag: chance.one_in(2),
            note: (!chance.one_in(3)).then(|| *chance.pick(&NOTES)),
            empty: false,
        }
    }

    fn column_of(&self, kind: Kind) -> Option<u32> {
        let at = self.columns.iter().position(|&k| k == kind)?;
        Some(self.left + at as u32)
    }

    /// A column's cell on a row as a formula names it, `#REF!` where the
    /// list has no such column, as Excel leaves a reference to one deleted.
    fn named(&self, kind: Kind, row: u32) -> String {
        match self.column_of(kind) {
            Some(c) => format!("{}{row}", column_letters(c)),
            None => "#REF!".to_string(),
        }
    }

    fn first(&self) -> u32 {
        self.top + 1
    }

    fn last(&self) -> u32 {
        self.top + self.lines.len() as u32
    }

    fn total_row(&self) -> u32 {
        self.last() + 1
    }

    fn cell(&self, kind: Kind, line: &Line, row: u32) -> Option<Cell> {
        let broken = || Some(Held::Error("#REF!".to_string()));
        let both = self.column_of(Kind::Count).is_some() && self.column_of(Kind::Price).is_some();
        let count = f64::from(line.count);
        Some(match kind {
            Kind::Item => text(&line.item),
            Kind::Count => number(count),
            Kind::Price => number(line.price),
            Kind::Flag => Cell {
                value: Some(Held::Bool(line.flag)),
                formula: None,
            },
            Kind::Note => text(line.note?),
            Kind::Cost => formula(
                &format!(
                    "{}*{}",
                    self.named(Kind::Count, row),
                    self.named(Kind::Price, row)
                ),
                if both {
                    number(count * line.price).value
                } else {
                    broken()
                },
            ),
            Kind::Share => {
                let all = match self.column_of(Kind::Count) {
                    Some(c) => {
                        let letters = column_letters(c);
                        format!("{letters}${}:{letters}${}", self.first(), self.last())
                    }
                    None => "#REF!".to_string(),
                };
                formula(
                    &format!("{}/SUM({all})", self.named(Kind::Count, row)),
                    number(count / 100.0).value,
                )
            }
            Kind::Rated => formula(
                &format!("{}*Rates!$B$1", self.named(Kind::Price, row)),
                number(line.price * 1.5).value,
            ),
            Kind::Size => formula(
                &format!("IF({}>10,\"many\",\"few\")", self.named(Kind::Count, row)),
                Some(Held::Text(
                    if line.count > 10 { "many" } else { "few" }.to_string(),
                )),
            ),
            Kind::Split => formula(
                &format!("{}/0", self.named(Kind::Count, row)),
                Some(Held::Error("#DIV/0!".to_string())),
            ),
        })
    }

    fn cells(&self) -> BTreeMap<(u32, u32), Cell> {
        let mut cells = BTreeMap::new();
        let column = |j: usize| self.left + j as u32;
        for (j, kind) in self.columns.iter().enumerate() {
            cells.insert((self.top, column(j)), text(kind.header()));
        }
        for (i, line) in self.lines.iter().enumerate() {
            if line.empty {
                continue;
            }
            let row = self.first() + i as u32;
            let named = self
                .stale
                .iter()
                .find(|s| s.0 == line.id)
                .map_or(row, |s| s.1);
            for (j, &kind) in self.columns.iter().enumerate() {
                let reads = if matches!(kind, Kind::Item | Kind::Count | Kind::Price) {
                    row
                } else {
                    named
                };
                if let Some(cell) = self.cell(kind, line, reads) {
                    cells.insert((row, column(j)), cell);
                }
            }
        }
        if self.total && !self.lines.is_empty() {
            let row = self.total_row();
            for (j, &kind) in self.columns.iter().enumerate() {
                let letters = column_letters(column(j));
                let range = format!("{letters}{}:{letters}{}", self.first(), self.last());
                let held = match kind {
                    Kind::Item => text("Total"),
                    Kind::Count => formula(
                        &format!("SUM({range})"),
                        number(self.lines.iter().map(|l| f64::from(l.count)).sum()).value,
                    ),
                    Kind::Cost => formula(
                        &format!("SUM({range})"),
                        number(
                            self.lines
                                .iter()
                                .map(|l| f64::from(l.count) * l.price)
                                .sum(),
                        )
                        .value,
                    ),
                    _ => continue,
                };
                cells.insert((row, column(j)), held);
            }
        }
        cells
    }

    fn sheet(&self) -> Sheet {
        let mut s = sheet(&self.name, self.cells());
        let right = self.left + self.columns.len() as u32 - 1;
        s.table = Some((
            self.table_name(),
            format!(
                "{}:{}",
                cell_ref(self.top, self.left),
                cell_ref(self.last().max(self.top + 1), right)
            ),
        ));
        s
    }

    /// The Table's name: the sheet's without what a Table's name cannot hold.
    fn table_name(&self) -> String {
        format!("{}Parts", self.name.replace([' ', '.', '\''], ""))
    }

    /// One thing done to the list, and its word for the case's title.
    fn change(&mut self, chance: &mut Chance) -> &'static str {
        let n = self.lines.len();
        match chance.below(14) {
            0 | 1 => {
                let at = chance.below(n + 1);
                for k in 0..1 + chance.below(3) {
                    let line = self.line(chance);
                    self.lines.insert(at + k, line);
                }
                "lines-in"
            }
            2 | 3 if n > 2 => {
                let at = chance.below(n - 1);
                let count = (1 + chance.below(2)).min(n - at - 1);
                self.lines.drain(at..at + count);
                "lines-out"
            }
            4 | 5 if n > 0 => {
                for _ in 0..1 + chance.below(3) {
                    let at = chance.below(n);
                    let line = &mut self.lines[at];
                    match chance.below(5) {
                        0 => line.count += 1 + chance.below(5) as u32,
                        1 => line.price = *chance.pick(&PRICES),
                        2 => line.item = chance.pick(&ITEMS).to_string(),
                        3 => line.flag = !line.flag,
                        _ => line.note = Some(*chance.pick(&NOTES)),
                    }
                }
                "edits"
            }
            6 if n > 1 => {
                self.lines.sort_by(|a, b| a.item.cmp(&b.item));
                "sorted"
            }
            7 if n > 1 => {
                for i in (1..n).rev() {
                    self.lines.swap(i, chance.below(i + 1));
                }
                "shuffled"
            }
            8 => {
                let free: Vec<Kind> = [
                    Kind::Flag,
                    Kind::Note,
                    Kind::Share,
                    Kind::Rated,
                    Kind::Size,
                    Kind::Split,
                ]
                .into_iter()
                .filter(|k| !self.columns.contains(k))
                .collect();
                if free.is_empty() {
                    return "nothing";
                }
                let at = 1 + chance.below(self.columns.len());
                self.columns.insert(at, *chance.pick(&free));
                "column-in"
            }
            9 if self.columns.len() > 2 => {
                let at = 1 + chance.below(self.columns.len() - 1);
                self.columns.remove(at);
                "column-out"
            }
            10 => {
                self.top += 1 + chance.below(2) as u32;
                "moved-down"
            }
            11 => {
                self.left += 1;
                "moved-right"
            }
            12 if n > 0 => {
                let at = chance.below(n);
                let mut copy = self.lines[at].clone();
                self.next_id += 1;
                copy.id = self.next_id;
                if chance.one_in(2) {
                    copy.empty = true;
                }
                self.lines.insert(at, copy);
                "line-copied"
            }
            13 if n > 0 => {
                // The lines keep the rows their formulas named: said before
                // a later change moves them.
                self.stale = self
                    .lines
                    .iter()
                    .enumerate()
                    .filter(|_| chance.one_in(2))
                    .map(|(i, l)| (l.id, self.first() + i as u32))
                    .collect();
                "left-behind"
            }
            _ => "nothing",
        }
    }
}

/// A workbook about one ledger: its sheet, the rates its formulas read, a
/// summary that reads it from another sheet, a name and a Table on it.
fn about(ledger: &Ledger, extra: usize) -> Book {
    let total = ledger.total_row();
    let cost = ledger.named(Kind::Cost, total);
    let cost_fixed = match ledger.column_of(Kind::Cost) {
        Some(c) => format!("${}${total}", column_letters(c)),
        None => "#REF!".to_string(),
    };
    let count = ledger.named(Kind::Count, ledger.first());
    let own = sheet_prefix(&ledger.name);
    let mut summary = BTreeMap::new();
    summary.insert((1, 1), text("Summary"));
    summary.insert(
        (2, 1),
        formula(&format!("{own}!{cost}"), number(12.5).value),
    );
    summary.insert(
        (3, 1),
        formula(
            &format!("SUM({own}!{0}:{0})", column_letters(ledger.left + 1)),
            number(40.0).value,
        ),
    );
    summary.insert(
        (4, 1),
        formula(
            &format!("COUNTA({own}!{0}:{1})", ledger.first(), ledger.last()),
            number(9.0).value,
        ),
    );
    summary.insert(
        (5, 1),
        formula(&format!("{own}!{count}+Rate"), number(3.0).value),
    );
    let mut rates = BTreeMap::new();
    rates.insert((1, 1), text("rate"));
    rates.insert((1, 2), number(1.5));
    let mut book = Book {
        sheets: vec![
            ledger.sheet(),
            sheet("Rates", rates),
            sheet("Summary", summary),
        ],
        names: vec![
            ("Rate".to_string(), None, "Rates!$B$1".to_string()),
            ("Total".to_string(), None, format!("{own}!{cost_fixed}")),
            (
                "First".to_string(),
                Some(0),
                format!("{own}!{count}:{}", ledger.named(Kind::Count, ledger.last())),
            ),
        ],
    };
    match extra % 5 {
        1 => book.sheets[1].state = Visibility::Hidden,
        2 => book
            .sheets
            .push(sheet("Notes", BTreeMap::from([((1, 1), text("n"))]))),
        3 => book.sheets[2].state = Visibility::VeryHidden,
        _ => {}
    }
    book
}

fn ledger_case(seed: u64) -> (String, Book, Book) {
    let mut chance = Chance(seed);
    let name = *chance.pick(&["Ledger", "Q4 Plan", "Parts.2024", "It's"]);
    let lines = 2 + chance.below(8);
    let before = Ledger::made(name, &mut chance, lines);
    let mut after = before.clone();
    let mut title = format!("ledger {seed}");
    for _ in 0..1 + chance.below(3) {
        let _ = write!(title, " {}", after.change(&mut chance));
    }
    let old = about(&before, chance.below(5));
    let mut new = about(&after, chance.below(5));
    if chance.one_in(6) {
        new.sheets[0].name = new.sheets[0].name.to_uppercase();
    }
    if chance.one_in(8) {
        new.names.retain(|n| n.0 != "Rate");
        new.names
            .push(("Extra".to_string(), None, "42".to_string()));
    }
    (title, old, new)
}

// ---------------------------------------------------------------------
//  Every kind of reference, to a list that moves
// ---------------------------------------------------------------------

/// A sheet of labels beside formulas that read the ledger in each way a
/// formula can, written once and never again: when the ledger's rows and
/// columns move, every one is an old formula to read as Excel would have
/// rewritten it.
fn zoo(ledger: &Ledger, chance: &mut Chance, labels: &[usize]) -> Sheet {
    let d = sheet_prefix(&ledger.name);
    let (r1, r2) = (ledger.first(), ledger.last().max(ledger.first()));
    let mid = r1 + chance.below((r2 - r1 + 1) as usize) as u32;
    let a = column_letters(ledger.left);
    let b = column_letters(ledger.left + 1);
    let c = column_letters(ledger.left + 2);
    let shapes = [
        format!("{d}!{b}{mid}"),
        format!("{d}!${b}${mid}"),
        format!("{d}!{b}${r1}:{c}{r2}"),
        format!("SUM({d}!{b}:{b})"),
        format!("SUM({d}!${a}:${c})"),
        format!("COUNTA({d}!{r1}:{mid})"),
        format!("COUNTA({d}!${mid}:${mid})"),
        format!("SUM({d}!{c}{r2}:{b}{r1})"),
        format!("{d}!{b}{mid}#"),
        format!("{d}!{a}{mid}&\"{d}!{b}{mid}\""),
        format!("INDIRECT(\"{d}!{b}{mid}\")+OFFSET({d}!{b}{mid},1,0)"),
        format!("{d}!#REF!+{d}!{b}{mid}"),
        format!("#REF!{b}{mid}+1"),
        format!("SUM(Jan:Dec!{b}{mid})"),
        format!("[1]{d}!{b}{mid}+[Book.xlsx]Sheet1!A1"),
        format!("Rate*{}[Qty]", ledger.table_name()),
        format!("{d}!{b}{mid}+Rates!B1+A1"),
        format!("{}!{}{mid}", d.to_lowercase(), b.to_lowercase()),
        format!("{d}!XFD1048576+{d}!{a}1048576"),
        format!("SUM({d}!{b}{mid}:{b}{mid})*B{mid}"),
        format!("LOG10({d}!{b}{r1})+{b}{mid}"),
        format!("{d}!{b}{r1}:{d}!{b}{r2}"),
    ];
    let mut cells = BTreeMap::new();
    cells.insert((1, 1), text("Label"));
    cells.insert((1, 2), text("Reads"));
    for (i, &label) in labels.iter().enumerate() {
        let row = 2 + i as u32;
        cells.insert((row, 1), text(&format!("r{label}")));
        let shape = &shapes[label % shapes.len()];
        cells.insert((row, 2), formula(shape, number(label as f64).value));
        if label % 3 == 0 {
            cells.insert((row, 3), number(label as f64 / 4.0));
        }
    }
    sheet("Zoo", cells)
}

fn zoo_case(seed: u64) -> (String, Book, Book) {
    let mut chance = Chance(seed ^ 0x5A5A);
    let name = *chance.pick(&["Data", "Q4 Plan", "Data"]);
    let lines = 4 + chance.below(6);
    let before = Ledger::made(name, &mut chance, lines);
    let mut after = before.clone();
    let mut title = format!("zoo {seed}");
    for _ in 0..1 + chance.below(2) {
        let _ = write!(title, " {}", after.change(&mut chance));
    }
    let mut labels: Vec<usize> = (0..8 + chance.below(18)).collect();
    let mut old = about(&before, 0);
    let mut zoo_chance = Chance(seed ^ 0xA5A5);
    old.sheets.push(zoo(&before, &mut zoo_chance, &labels));
    // The zoo's own lines move too: some go, some come.
    match chance.below(4) {
        0 => {
            let at = chance.below(labels.len());
            labels.insert(at, 100 + chance.below(40));
            labels.insert(at, 200 + chance.below(40));
            title.push_str(" zoo-in");
        }
        1 => {
            let at = chance.below(labels.len() - 2);
            labels.drain(at..at + 2);
            title.push_str(" zoo-out");
        }
        _ => {}
    }
    let mut new = about(&after, 0);
    let mut zoo_chance = Chance(seed ^ 0xA5A5);
    new.sheets.push(zoo(&before, &mut zoo_chance, &labels));
    (title, old, new)
}

// ---------------------------------------------------------------------
//  Cells with no order to them
// ---------------------------------------------------------------------

fn scattered(chance: &mut Chance, rows: u32, columns: u32) -> BTreeMap<(u32, u32), Cell> {
    let mut cells = BTreeMap::new();
    for row in 1..=rows {
        for column in 1..=columns {
            if chance.one_in(3) {
                continue;
            }
            let held = match chance.below(9) {
                0 | 1 => number(chance.below(50) as f64),
                2 => number(chance.below(1000) as f64 / 8.0),
                3 => text(chance.pick(&ITEMS)),
                4 => text(&format!("{} {}", chance.pick(&ITEMS), chance.below(1000))),
                5 => formula(
                    &format!(
                        "{}+1",
                        cell_ref(row, 1 + chance.below(columns as usize) as u32)
                    ),
                    number(chance.below(9) as f64).value,
                ),
                6 => formula(
                    &format!(
                        "SUM({}:{})",
                        cell_ref(1 + chance.below(rows as usize) as u32, column),
                        cell_ref(1 + chance.below(rows as usize) as u32, column)
                    ),
                    number(chance.below(99) as f64).value,
                ),
                7 => Cell {
                    value: Some(Held::Bool(chance.one_in(2))),
                    formula: None,
                },
                _ => formula(&format!("${}$1&\"x\"", column_letters(column)), None),
            };
            cells.insert((row, column), held);
        }
    }
    cells
}

/// Rows and columns put in and taken out of a sheet by place alone, its
/// formulas left as they were.
fn shifted(
    cells: &BTreeMap<(u32, u32), Cell>,
    chance: &mut Chance,
    title: &mut String,
) -> BTreeMap<(u32, u32), Cell> {
    let mut cells = cells.clone();
    for _ in 0..1 + chance.below(3) {
        let rows = cells.keys().map(|k| k.0).max().unwrap_or(1);
        let columns = cells.keys().map(|k| k.1).max().unwrap_or(1);
        let moved = |cells: &BTreeMap<(u32, u32), Cell>,
                     f: &dyn Fn(u32, u32) -> Option<(u32, u32)>| {
            cells
                .iter()
                .filter_map(|(&(r, c), cell)| f(r, c).map(|at| (at, cell.clone())))
                .collect::<BTreeMap<_, _>>()
        };
        match chance.below(7) {
            0 | 1 => {
                let at = 1 + chance.below(rows as usize) as u32;
                cells = moved(&cells, &|r, c| Some((if r >= at { r + 1 } else { r }, c)));
                if chance.one_in(2) {
                    cells.insert((at, 1), text("put in"));
                    cells.insert((at, 2), number(f64::from(at)));
                }
                title.push_str(" row-in");
            }
            2 => {
                let at = 1 + chance.below(rows as usize) as u32;
                cells = moved(&cells, &|r, c| match r.cmp(&at) {
                    std::cmp::Ordering::Less => Some((r, c)),
                    std::cmp::Ordering::Equal => None,
                    std::cmp::Ordering::Greater => Some((r - 1, c)),
                });
                title.push_str(" row-out");
            }
            3 => {
                let at = 1 + chance.below(columns as usize) as u32;
                cells = moved(&cells, &|r, c| Some((r, if c >= at { c + 1 } else { c })));
                title.push_str(" column-in");
            }
            4 => {
                let at = 1 + chance.below(columns as usize) as u32;
                cells = moved(&cells, &|r, c| match c.cmp(&at) {
                    std::cmp::Ordering::Less => Some((r, c)),
                    std::cmp::Ordering::Equal => None,
                    std::cmp::Ordering::Greater => Some((r, c - 1)),
                });
                title.push_str(" column-out");
            }
            _ => {
                let keys: Vec<(u32, u32)> = cells.keys().copied().collect();
                for _ in 0..1 + chance.below(3) {
                    if keys.is_empty() {
                        break;
                    }
                    let at = *chance.pick(&keys);
                    match chance.below(3) {
                        0 => {
                            cells.insert(at, number(900.0 + chance.below(90) as f64));
                        }
                        1 => {
                            cells.remove(&at);
                        }
                        _ => {
                            if let Some(cell) = cells.get_mut(&at) {
                                if cell.formula.is_some() {
                                    cell.value = number(700.0 + chance.below(90) as f64).value;
                                }
                            }
                        }
                    }
                }
                title.push_str(" edits");
            }
        }
    }
    cells
}

fn scatter_case(seed: u64) -> (String, Book, Book) {
    let mut chance = Chance(seed ^ 0x33CC);
    let mut title = format!("scatter {seed}");
    let rows = 3 + chance.below(9) as u32;
    let columns = 2 + chance.below(5) as u32;
    let before = scattered(&mut chance, rows, columns);
    let after = shifted(&before, &mut chance, &mut title);
    let other = scattered(&mut chance, 3, 3);
    let old = Book {
        sheets: vec![sheet("Sheet1", before), sheet("Other", other.clone())],
        names: vec![("Spot".to_string(), None, "Sheet1!$B$2:$C$3".to_string())],
    };
    let new = Book {
        sheets: vec![sheet("Sheet1", after), sheet("Other", other)],
        names: vec![("Spot".to_string(), None, "Sheet1!$B$2:$C$3".to_string())],
    };
    (title, old, new)
}

// ---------------------------------------------------------------------
//  A sheet whose columns hold more than a column's sample keeps
// ---------------------------------------------------------------------

/// A list of many lines, each column holding more different things than the
/// sixty-four the comparison keeps of one, with a share of one column
/// written over: whether that column is still found is decided by the order
/// of the numbers standing for what it holds.
fn wide_case(seed: u64) -> (String, Book, Book) {
    let mut chance = Chance(seed ^ 0x0F0F);
    let lines = 70 + chance.below(40);
    let columns = 4 + chance.below(3);
    let share = *chance.pick(&[30, 45, 50, 55, 70, 90]);
    let mut title = format!("wide {seed} {lines}x{columns} share-{share}");
    let mut grid: Vec<Vec<Cell>> = (0..lines)
        .map(|i| {
            (0..columns)
                .map(|j| match j {
                    0 => text(&format!("K{:04}", i * 7 + 3)),
                    1 => number((i * 13 + 5) as f64 / 4.0),
                    2 => text(&format!("{} {}", ITEMS[i % ITEMS.len()], i * 3)),
                    3 => formula(&format!("B{0}*2+C{0}", i + 2), number(i as f64).value),
                    _ => number((i * (j + 3) + j) as f64),
                })
                .collect()
        })
        .collect();
    let render = |grid: &[Vec<Cell>], width: usize| {
        let mut cells = BTreeMap::new();
        for j in 0..width {
            cells.insert((1, 1 + j as u32), text(&format!("H{j}")));
        }
        for (i, line) in grid.iter().enumerate() {
            for (j, cell) in line.iter().enumerate() {
                cells.insert((2 + i as u32, 1 + j as u32), cell.clone());
            }
        }
        cells
    };
    let before = render(&grid, columns);
    let over = 1 + chance.below(columns - 1);
    for (i, line) in grid.iter_mut().enumerate() {
        if chance.below(100) < share {
            line[over] = text(&format!("over {i}"));
        }
    }
    let mut width = columns;
    if chance.one_in(2) {
        let at = chance.below(columns + 1);
        for (i, line) in grid.iter_mut().enumerate() {
            line.insert(at, number(5000.0 + i as f64));
        }
        width += 1;
        title.push_str(" column-in");
    }
    if chance.one_in(2) {
        let at = chance.below(grid.len());
        let mut line = grid[at].clone();
        line[0] = text("K-new");
        grid.insert(at, line);
        title.push_str(" line-in");
    }
    if chance.one_in(3) {
        let at = chance.below(grid.len() - 1);
        grid.remove(at);
        title.push_str(" line-out");
    }
    let after = render(&grid, width);
    (
        title,
        Book {
            sheets: vec![sheet("Wide", before)],
            names: Vec::new(),
        },
        Book {
            sheets: vec![sheet("Wide", after)],
            names: Vec::new(),
        },
    )
}

// ---------------------------------------------------------------------
//  Cases written by hand
// ---------------------------------------------------------------------

/// A sheet's cells written as rows of words, `.` a blank: a number where
/// the word reads as one, `=B2*2|8` a formula and its saved value, `true`
/// and `false`, `#N/A` an error, `'5` a text whatever it reads as, `~` the
/// empty text, `@2024-01-31` a date, and any other word a text, its `_` a
/// space.
fn grid(rows: &[&str]) -> BTreeMap<(u32, u32), Cell> {
    fn held(word: &str) -> Option<Held> {
        Some(if word == "true" || word == "false" {
            Held::Bool(word == "true")
        } else if let Some(t) = word.strip_prefix('\'') {
            Held::Text(t.replace('_', " "))
        } else if word == "~" {
            Held::Text(String::new())
        } else if let Some(d) = word.strip_prefix('@') {
            Held::Date(d.to_string())
        } else if word.starts_with('#') {
            Held::Error(word.to_string())
        } else if word.parse::<f64>().is_ok() || word.contains(',') {
            Held::Number(word.to_string())
        } else {
            Held::Text(word.replace('_', " "))
        })
    }
    let mut cells = BTreeMap::new();
    for (r, row) in rows.iter().enumerate() {
        for (c, word) in row.split_whitespace().enumerate() {
            if word == "." {
                continue;
            }
            let cell = match word.strip_prefix('=') {
                Some(f) => match f.rsplit_once('|') {
                    Some((f, v)) => formula(f, held(v)),
                    None => formula(f, None),
                },
                None => Cell {
                    value: held(word),
                    formula: None,
                },
            };
            cells.insert((r as u32 + 1, c as u32 + 1), cell);
        }
    }
    cells
}

fn one(name: &str, rows: &[&str]) -> Book {
    Book {
        sheets: vec![sheet(name, grid(rows))],
        names: Vec::new(),
    }
}

fn by_hand() -> Vec<(String, Book, Book)> {
    const PARTS: [&str; 6] = [
        "Item Qty Cost",
        "bolt 4 =B2*2|8",
        "nut 9 =B3*2|18",
        "gear 2 =B4*2|4",
        "cam 7 =B5*2|14",
        "Total . =SUM(C2:C5)|44",
    ];
    let mut out: Vec<(String, Book, Book)> = Vec::new();
    let mut case = |title: &str, old: Book, new: Book| out.push((title.to_string(), old, new));
    case(
        "the same workbook",
        one("Ledger", &PARTS),
        one("Ledger", &PARTS),
    );
    case(
        "one cell typed over",
        one("Ledger", &PARTS),
        one(
            "Ledger",
            &[
                PARTS[0],
                "bolt 5 =B2*2|10",
                PARTS[2],
                PARTS[3],
                PARTS[4],
                "Total . =SUM(C2:C5)|46",
            ],
        ),
    );
    case(
        "a row put in as Excel writes it",
        one("Ledger", &PARTS),
        one(
            "Ledger",
            &[
                PARTS[0],
                PARTS[1],
                PARTS[2],
                "belt 5 =B4*2|10",
                "gear 2 =B5*2|4",
                "cam 7 =B6*2|14",
                "Total . =SUM(C2:C6)|54",
            ],
        ),
    );
    case(
        "a row put in and its formulas left behind",
        one("Ledger", &PARTS),
        one(
            "Ledger",
            &[
                PARTS[0],
                PARTS[1],
                PARTS[2],
                "belt 5 =B4*2|10",
                "gear 2 =B4*2|4",
                "cam 7 =B5*2|14",
                "Total . =SUM(C2:C5)|54",
            ],
        ),
    );
    case(
        "a row taken out that a formula read",
        one(
            "Ledger",
            &[
                PARTS[0],
                PARTS[1],
                PARTS[2],
                PARTS[3],
                PARTS[4],
                "Total . =C3+C4|22",
            ],
        ),
        one(
            "Ledger",
            &[
                PARTS[0],
                PARTS[1],
                "gear 2 =B3*2|4",
                "cam 7 =B4*2|14",
                "Total . =#REF!+C3|#REF!",
            ],
        ),
    );
    case(
        "a row typed under the last",
        one("Ledger", &PARTS[..5]),
        one(
            "Ledger",
            &[
                PARTS[0],
                PARTS[1],
                PARTS[2],
                PARTS[3],
                PARTS[4],
                "shaft 1 =B6*2|2",
            ],
        ),
    );
    case(
        "a sheet sorted",
        one("Ledger", &PARTS),
        one(
            "Ledger",
            &[
                PARTS[0],
                "cam 7 =B2*2|14",
                "gear 2 =B3*2|4",
                "nut 9 =B4*2|18",
                "bolt 4 =B5*2|8",
                PARTS[5],
            ],
        ),
    );
    case(
        "an empty row put in and one above an empty one",
        one("Gaps", &["a 1", ". .", "z 26", "y 25", ". .", "x 24"]),
        one(
            "Gaps",
            &["a 1", "b 2", ". .", "z 26", ". .", "y 25", ". .", "x 24"],
        ),
    );
    case(
        "a column put in with a row beside it",
        one("Ledger", &PARTS),
        one(
            "Ledger",
            &[
                "Item Qty Tax Cost",
                "bolt 4 0.5 =B2*2|8",
                "nut 9 0.5 =B3*2|18",
                "pin 8 0.5 =B4*2|16",
                "gear 2 0.5 =B5*2|4",
                "cam 7 0.5 =B6*2|14",
                "Total . . =SUM(D2:D6)|60",
            ],
        ),
    );
    case(
        "a column taken out and two rows",
        one(
            "Ledger",
            &[
                "Item Qty Tax Cost",
                "bolt 4 0.5 =B2*2|8",
                "nut 9 0.5 =B3*2|18",
                "pin 8 0.5 =B4*2|16",
                "gear 2 0.5 =B5*2|4",
                "cam 7 0.5 =B6*2|14",
                "Total . . =SUM(D2:D6)|60",
            ],
        ),
        one(
            "Ledger",
            &[
                "Item Qty Cost",
                "bolt 4 =B2*2|8",
                "pin 8 =B3*2|16",
                "cam 7 =B4*2|14",
                "Total . =SUM(C2:C4)|38",
            ],
        ),
    );
    case(
        "lines that are all alike",
        one(
            "Same",
            &[
                "h h", "a 1", "a 1", "a 1", "b 2", "b 2", "a 1", "a 1", "end 9",
            ],
        ),
        one(
            "Same",
            &[
                "h h", "a 1", "a 1", "b 2", "a 1", "b 2", "b 2", "a 1", "a 1", "a 2", "end 9",
            ],
        ),
    );
    case(
        "numbers as numbers, the rest by kind and text",
        one(
            "Kinds",
            &[
                "800 1e3 -0 0.1 1,5 5 true #N/A ~ @2024-01-31 =1+1|2 =A1 text",
                "1 2 3 4 5 6 7 8 9 10 11 12 13",
            ],
        ),
        one(
            "Kinds",
            &[
                "800.0 1000 0 0.10000000000000002 1,5 '5 'true #DIV/0! . @2024-02-01 =1+1 2 'text",
                "1 2 3 4 5 6 7 8 9 10 11 12 13",
            ],
        ),
    );
    case(
        "one result moved and nothing else",
        one("Calc", &["5 =A1*2|10", "6 =A2*2|12"]),
        one("Calc", &["5 =A1*2|11", "6 =A2*2|12"]),
    );
    case(
        "results moved alone, which looks for no row",
        one("Calc", &["5 =A1*2|10", "6 =A2*2|12", "7 =A3*2|14"]),
        one("Calc", &["5 =A1*2|11", "6 =A2*2|13", "7 =A3*2|15"]),
    );
    case(
        "far apart, with rows put in between",
        Book {
            sheets: vec![sheet(
                "Far",
                BTreeMap::from([
                    ((1, 1), text("top")),
                    ((2, 1), number(1.0)),
                    ((5000, 1), text("middle")),
                    ((5000, 3), formula("A2+A9000", number(4.0).value)),
                    ((9000, 1), text("bottom")),
                    ((9000, 2), number(3.0)),
                ]),
            )],
            names: Vec::new(),
        },
        Book {
            sheets: vec![sheet(
                "Far",
                BTreeMap::from([
                    ((1, 1), text("top")),
                    ((2, 1), number(1.0)),
                    ((3, 1), text("new")),
                    ((5002, 1), text("middle")),
                    ((5002, 3), formula("A2+A9005", number(4.0).value)),
                    ((9005, 1), text("bottom")),
                    ((9005, 2), number(3.0)),
                ]),
            )],
            names: Vec::new(),
        },
    );
    // Sheets and what a workbook names: taken out, put in, hidden, spelled
    // in another case, and a name of one sheet's own.
    let named = |sheets: Vec<Sheet>, names: &[(&str, Option<usize>, &str)]| Book {
        sheets,
        names: names
            .iter()
            .map(|(n, l, r)| (n.to_string(), *l, r.to_string()))
            .collect(),
    };
    let hidden = |mut s: Sheet, state: Visibility| {
        s.state = state;
        s
    };
    let tabled = |mut s: Sheet, name: &str, range: &str| {
        s.table = Some((name.to_string(), range.to_string()));
        s
    };
    case(
        "sheets taken out, put in, hidden and spelled again; names and a Table",
        named(
            vec![
                tabled(
                    sheet("Model", grid(&["1 2", "3 =A1+A2|4"])),
                    "Sales",
                    "A1:B2",
                ),
                hidden(sheet("Gone", grid(&["1"])), Visibility::Hidden),
                sheet("Shy", grid(&["2"])),
                hidden(sheet("Q4 Plan", grid(&["x"])), Visibility::VeryHidden),
            ],
            &[
                ("Rate", None, "Model!$B$2"),
                ("Old", None, "1"),
                ("Local", Some(0), "Model!$A$1"),
                ("local", Some(3), "'Q4 Plan'!$A$1"),
            ],
        ),
        named(
            vec![
                sheet("Q4 Plan", grid(&["x"])),
                tabled(
                    sheet("model", grid(&["1 2", "3 =A1+A2|5"])),
                    "sales",
                    "A1:B3",
                ),
                hidden(sheet("Shy", grid(&["2"])), Visibility::Hidden),
                sheet("Added", grid(&["9"])),
                sheet("It's", grid(&["8"])),
            ],
            &[
                ("RATE", None, "Model!$B$3"),
                ("New", None, "2"),
                ("Local", Some(1), "Model!$A$2"),
                ("local", Some(0), "'Q4 Plan'!$A$1"),
                ("\u{e9}t\u{e9}", None, "3"),
            ],
        ),
    );
    case(
        "texts a line cannot hold as they are",
        Book {
            sheets: vec![sheet(
                "Texts",
                BTreeMap::from([
                    ((1, 1), text("say \"hi\"")),
                    ((1, 2), text("back\\slash")),
                    ((2, 1), text("two\nlines")),
                    ((2, 2), text("a\ttab")),
                    ((3, 1), text("caf\u{e9} \u{65e5}\u{672c} \u{1F600}")),
                    ((3, 2), text(" kept ")),
                ]),
            )],
            names: Vec::new(),
        },
        Book {
            sheets: vec![sheet(
                "Texts",
                BTreeMap::from([
                    ((1, 1), text("say \"bye\"")),
                    ((1, 2), text("back\\\\slash")),
                    ((2, 1), text("two\nlines!")),
                    ((2, 2), text("a\ttab ")),
                    ((3, 1), text("caf\u{e9} \u{65e5}\u{672c} \u{1F601}")),
                    ((3, 2), text("kept")),
                ]),
            )],
            names: Vec::new(),
        },
    );
    // What the cases above left free. Each was found by breaking one rule in
    // the add-in's writing of the comparison and seeing no case stop, and its
    // comment names the rule it holds.
    //
    // A gap's places paired from its top and from its bottom: the two empty
    // rows stay one above the new lines and one below them.
    case(
        "two empty rows, and lines put in between them",
        one("Gaps", &["a 1", ". .", ". .", "b 2", "c 3", "d 4"]),
        one(
            "Gaps",
            &[
                "a 1",
                ". .",
                "x 7 8 9 10",
                ". .",
                ". .",
                "b 2",
                "c 3",
                "d 4",
            ],
        ),
    );
    // What a pair of a gap's places costs is the more that either holds,
    // and not the two together.
    case(
        "lines between two that stand, none like another",
        one(
            "Gaps",
            &[
                "h 0",
                "p1 p2 p3 p4 p5",
                "q1 q2 q3 q4 q5",
                "t 1",
                "u 2",
                "v 3",
                "w 4",
            ],
        ),
        one(
            "Gaps",
            &["h 0", "r1 r2 r3", ". .", "s1", "t 1", "u 2", "v 3", "w 4"],
        ),
    );
    // A range's end that is pushed off the sheet stays the sheet's last row.
    case(
        "a range that reaches the last row, and a row put in",
        one(
            "Ledger",
            &[
                "Item Qty",
                "bolt 4",
                "nut 9",
                "gear 2",
                ". . . =SUM(B1:B1048576)|15",
            ],
        ),
        one(
            "Ledger",
            &[
                "Item Qty",
                "bolt 4",
                "belt 5",
                "nut 9",
                "gear 2",
                ". . . =SUM(B1:B1048576)|15",
            ],
        ),
    );
    // Lines alike at a stretch's end are paired from its end.
    case(
        "lines alike, and one put in above the last of them",
        one("Same", &["d 1", "d 1", "u 3", "v 4", "w 5"]),
        one("Same", &["d 1", "n 9", "d 1", "d 1", "u 3", "v 4", "w 5"]),
    );
    // The first with the first and the second with the second, where that
    // does as well as any pairing.
    case(
        "a line as like one as another, the second of two",
        one(
            "Like",
            &[
                "h 0", "a 1", "p1 p2 p3", "k v w", "t1 11", "t2 12", "t3 13", "t4 14", "t5 15",
            ],
        ),
        one(
            "Like",
            &[
                "h 0", "n 9", "a 1", "k v x", "k v y", "t1 11", "t2 12", "t3 13", "t4 14", "t5 15",
            ],
        ),
    );
    // Of two pairings that do as well, the one that passes an old line first.
    case(
        "a line as like one as another, the first of two",
        one(
            "Like",
            &[
                "h 0", "p1 p2 p3", "k v w", "t1 11", "t2 12", "t3 13", "t4 14", "t5 15",
            ],
        ),
        one(
            "Like",
            &[
                "h 0", "k v x", "q1 q2", "k v y", "t1 11", "t2 12", "t3 13", "t4 14", "t5 15",
            ],
        ),
    );
    // A row is what it holds and where across: the same text in the next
    // column is another row.
    case(
        "a cell that went across to the next column, under a line put in",
        one("Across", &["a b", "v .", "c d"]),
        one("Across", &["a b", "n .", ". v", "c d"]),
    );
    // A column put in is one more to say, so an answer that says as much as
    // comparing by address does not win.
    case(
        "one cell beside a new one, which says as much either way",
        one("Tie", &["x"]),
        one("Tie", &["n x"]),
    );
    // What a cell holds is its kind with its text.
    case(
        "a text that reads as a truth value is not one",
        one("Kinds", &["k1 v1", "'true 'true 'true", "k3 v3"]),
        one("Kinds", &["k1 v1", "n n2", "true true true", "k3 v3"]),
    );
    // A line stands once in each version, or it is no place to hold on to.
    case(
        "two lines alike, and one of them left",
        one(
            "Once",
            &[
                "h 0",
                "p1 p2 p3 p4 p5",
                "d 1",
                "d 1",
                "q9 8",
                "t1 11",
                "t2 12",
                "t3 13",
                "t4 14",
                "t5 15",
            ],
        ),
        one(
            "Once",
            &[
                "h 0",
                "q1 7",
                "d 1",
                "p1 p2 p3 p4 z",
                "t1 11",
                "t2 12",
                "t3 13",
                "t4 14",
                "t5 15",
            ],
        ),
    );
    // And the same of a line that stands twice in the newer version.
    case(
        "one line, and two alike where it stood",
        one(
            "Once",
            &[
                "h 0",
                "q1 7",
                "d 1",
                "p1 p2 p3 p4 z",
                "t1 11",
                "t2 12",
                "t3 13",
                "t4 14",
                "t5 15",
            ],
        ),
        one(
            "Once",
            &[
                "h 0",
                "p1 p2 p3 p4 p5",
                "d 1",
                "d 1",
                "q9 8",
                "t1 11",
                "t2 12",
                "t3 13",
                "t4 14",
                "t5 15",
            ],
        ),
    );
    // Another workbook's sheet of a moved sheet's name does not move.
    case(
        "a sheet of another workbook named as one that moved",
        one(
            "Ledger",
            &[
                "Item Qty",
                "bolt 4",
                "nut 9",
                ". . . =[1]Ledger!B3+[Book2.xlsx]Ledger!$B$3+B3|27",
            ],
        ),
        one(
            "Ledger",
            &[
                "Item Qty",
                "bolt 4",
                "belt 5",
                "nut 9",
                ". . . =[1]Ledger!B3+[Book2.xlsx]Ledger!$B$3+B4|27",
            ],
        ),
    );
    for least in [false, true] {
        let (title, old, new) = sample_case(least);
        case(&title, old, new);
    }
    out
}

/// A column of a hundred different texts, most of them written over, with a
/// column put in beside it, and found again all the same. The comparison
/// keeps the sixty-four smallest of the numbers standing for what a column
/// holds, and here exactly thirty-three of those are left, one more than
/// half. The texts left are chosen by their numbers: with `least` the
/// thirty-three smallest, so that keeping more than sixty-four would lose
/// the column; without it the thirty-second to the ninety-fifth, so that
/// keeping fewer would. Kept from the other end neither is found. A column
/// lost is another answer, so this is where the count and the order are
/// held, on both sides.
fn sample_case(least: bool) -> (String, Book, Book) {
    let number_of = |s: &str| {
        let datum = format!("\"{s}\"");
        align::number_of(std::iter::once(3).chain(datum.encode_utf16()))
    };
    let was: Vec<String> = (0..100).map(|i| format!("w{i:03}")).collect();
    let mut ranked: Vec<(u64, usize)> = was
        .iter()
        .enumerate()
        .map(|(i, s)| (number_of(s), i))
        .collect();
    ranked.sort_unstable();
    let stays = if least { 0..33 } else { 31..95 };
    // What is written over stands above every text that stays.
    let above = ranked[stays.end - 1].0;
    let mut now = was.clone();
    let mut spare = 0;
    for (rank, &(_, i)) in ranked.iter().enumerate() {
        if stays.contains(&rank) {
            continue;
        }
        now[i] = loop {
            let t = format!("over {spare}");
            spare += 1;
            if number_of(&t) > above {
                break t;
            }
        };
    }
    let mut before = BTreeMap::new();
    let mut after = BTreeMap::new();
    for i in 0..100u32 {
        let row = i + 1;
        let key = text(&format!("K{i:03}"));
        let amount = number(f64::from(i) + 0.5);
        before.insert((row, 1), key.clone());
        before.insert((row, 2), text(&was[i as usize]));
        before.insert((row, 3), amount.clone());
        after.insert((row, 1), key);
        after.insert((row, 2), number(5000.0 + f64::from(i)));
        after.insert((row, 3), text(&now[i as usize]));
        after.insert((row, 4), amount);
    }
    (
        format!(
            "a column's sample, the {} of its smallest left",
            if least { "first" } else { "last" }
        ),
        Book {
            sheets: vec![sheet("Sample", before)],
            names: Vec::new(),
        },
        Book {
            sheets: vec![sheet("Sample", after)],
            names: Vec::new(),
        },
    )
}

// ---------------------------------------------------------------------
//  What the reader read, and what the comparison answered
// ---------------------------------------------------------------------

fn plain(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for unit in s.encode_utf16() {
        if (0x20..0x7F).contains(&unit) && unit != 0x5C {
            out.push(unit as u8 as char);
        } else {
            let _ = write!(out, "\\u{unit:04X}");
        }
    }
    out
}

type ReadCell = (Option<Value>, Option<String>);

#[derive(Default)]
struct Read {
    cells: BTreeMap<(u32, u32), ReadCell>,
}

impl Sink for Read {
    fn row(&mut self, row: &Row<'_>) {
        match row {
            Row::Cell { addr, value, .. } => {
                if let Some(a) = parse_a1_range(addr) {
                    self.cells.entry((a.top, a.left)).or_default().0 = Some((*value).clone());
                }
            }
            Row::Formula { addr, text, .. } => {
                if let Some(a) = parse_a1_range(addr) {
                    self.cells.entry((a.top, a.left)).or_default().1 = Some((*text).to_string());
                }
            }
            _ => {}
        }
    }
}

fn told(source: &dyn Source, out: &mut String) {
    for (i, s) in source.sheets().iter().enumerate() {
        let mut read = Read::default();
        source
            .walk_sheet(i, &mut read)
            .expect("a case's sheet reads");
        let _ = writeln!(
            out,
            "sheet\t{}\t{}\t{}",
            s.visibility.word(),
            read.cells.len(),
            plain(&s.name)
        );
        for (&(row, column), (value, formula)) in &read.cells {
            let (kind, text, bits) = match value {
                None => ("-", String::new(), None),
                Some(Value::Number(n)) => match n.parse::<f64>() {
                    Ok(x) if x.is_finite() => ("n", n.clone(), Some(x.to_bits())),
                    _ => ("u", n.clone(), None),
                },
                Some(Value::Text(t)) => ("t", t.clone(), None),
                Some(Value::Bool(b)) => ("b", b.to_string(), None),
                Some(Value::Error(e)) => ("e", e.clone(), None),
                Some(Value::Date(d)) => ("d", d.clone(), None),
            };
            let bits = bits.map_or("-".to_string(), |b| format!("{b:016X}"));
            let formula = formula.as_deref().map_or("-".to_string(), plain);
            let _ = writeln!(
                out,
                "c\t{row}\t{column}\t{kind}\t{}\t{bits}\t{formula}",
                plain(&text)
            );
        }
    }
    for n in source.names().iter().filter(|n| !n.placeholder) {
        let _ = writeln!(
            out,
            "name\t{}\t{}",
            plain(&source.printed_name(n)),
            plain(&n.refers_to)
        );
    }
    for t in source.tables() {
        let place = format!(
            "{}!{}",
            sheet_prefix(&source.sheets()[t.sheet].name),
            t.range
        );
        let _ = writeln!(out, "table\t{}\t{}", plain(&t.name), plain(&place));
    }
}

#[derive(Default)]
struct Kept(Vec<String>);

impl ChangeSink for Kept {
    fn change(&mut self, change: &Change<'_>) {
        self.0.push(diff::line(change));
    }
}

fn answered(word: &str, stats: &DiffStats, kept: &Kept, out: &mut String) {
    let _ = writeln!(out, "{word}\t{}\t{}", kept.0.len(), stats.line());
    for row in &kept.0 {
        let _ = writeln!(out, "{}", plain(row));
    }
}

/// How many cases of each generated kind the repository's file holds:
/// ledgers, zoos, scatters and wides. Fewer than these still stopped every
/// rule of the add-in's comparison broken on purpose (a fifth as many did,
/// the cases by hand alone did not), and a longer run takes many times as
/// many.
const GENERATED: [u64; 4] = [24, 18, 14, 2];

/// A case as two packages, the bytes a door would be handed.
type Packaged = (String, Vec<u8>, Vec<u8>);

fn packaged(case: &(String, Book, Book)) -> Packaged {
    (case.0.clone(), package(&case.1), package(&case.2))
}

/// The repository's own pairs (`check_diff_golden`'s): the ledger a script
/// wrote, and a spreadsheet program's saves of it with rows put in and with
/// a column put in. They are the files a person compares first, so the
/// add-in is held to the door on them too, and they are files no generator
/// here wrote.
fn fixture_cases() -> Vec<Packaged> {
    let read = |name: &str| {
        let path = format!("{}/../scripts/reflect/{name}", env!("CARGO_MANIFEST_DIR"));
        std::fs::read(&path).unwrap_or_else(|e| panic!("{path} reads: {e}"))
    };
    vec![
        (
            "the repository's ledger, and its copy with rows put in and one taken out".to_string(),
            read("ledger.xlsx"),
            read("ledger_rows.xlsx"),
        ),
        (
            "the repository's ledger, and its copy with a column put in".to_string(),
            read("ledger.xlsx"),
            read("ledger_columns.xlsx"),
        ),
    ]
}

/// The cases as the file holds them: those written by hand, the
/// repository's own pairs, then `times` times the generated ones the
/// repository keeps.
fn cases_text(times: u64) -> String {
    let mut cases: Vec<Packaged> = by_hand().iter().map(packaged).collect();
    cases.extend(fixture_cases());
    for seed in 0..GENERATED[0] * times {
        cases.push(packaged(&ledger_case(seed)));
    }
    for seed in 0..GENERATED[1] * times {
        cases.push(packaged(&zoo_case(seed)));
    }
    for seed in 0..GENERATED[2] * times {
        cases.push(packaged(&scatter_case(seed)));
    }
    for seed in 0..GENERATED[3] * times {
        cases.push(packaged(&wide_case(seed)));
    }
    let mut out = String::from("frazaro-diff-cases 1\n");
    for (i, (title, old_bytes, new_bytes)) in cases.iter().enumerate() {
        let old = open(old_bytes, "old.xlsx").expect("a case's old workbook opens");
        let new = open(new_bytes, "new.xlsx").expect("a case's new workbook opens");
        let _ = writeln!(out, "case\t{}\t{}", i + 1, plain(title));
        out.push_str("book\told\n");
        told(old.as_ref(), &mut out);
        out.push_str("book\tnew\n");
        told(new.as_ref(), &mut out);
        let mut kept = Kept::default();
        let stats = diff::diff(old.as_ref(), new.as_ref(), &mut kept).expect("a case compares");
        answered("rows", &stats, &kept, &mut out);
        let mut kept = Kept::default();
        let stats = diff::diff_by_address(old.as_ref(), new.as_ref(), &mut kept)
            .expect("a case compares by address");
        answered("by-address", &stats, &kept, &mut out);
    }
    out
}

#[test]
fn the_cases_the_add_in_is_held_to_are_reproduced() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../scripts/reflect/diff_cases.txt"
    );
    let got = cases_text(1);
    if std::env::var_os("FRAZARO_BLESS").is_some() {
        std::fs::write(path, &got).expect("the cases are written");
        return;
    }
    let want = std::fs::read_to_string(path)
        .expect("scripts/reflect/diff_cases.txt reads")
        .replace("\r\n", "\n");
    if got != want {
        let line = got
            .lines()
            .zip(want.lines())
            .position(|(a, b)| a != b)
            .map(|i| i + 1)
            .unwrap_or(got.lines().count().min(want.lines().count()) + 1);
        panic!("the cases differ from scripts/reflect/diff_cases.txt at line {line}: the comparison or the cases' rule changed, so write the file again (FRAZARO_BLESS=1) and run the add-in's DiffTestCases over it, ? VlaDiffSelfTest() in Excel");
    }
}

/// The cases say something: most find a difference, and rows and columns
/// are found in many, since a file of cases that all answered nothing would
/// hold the add-in's comparison to nothing.
#[test]
fn the_cases_find_rows_columns_and_cells() {
    let text = cases_text(1);
    let count = |word: &str| text.lines().filter(|l| l.starts_with(word)).count();
    assert!(count("case\t") >= 85);
    assert!(count("(row-added ") >= 60);
    assert!(count("(row-removed ") >= 30);
    assert!(count("(column-added ") >= 10);
    assert!(count("(column-removed ") >= 5);
    assert!(count("(changed ") >= 1000);
    assert!(count("(sheet-") >= 10);
}

/// A longer file for a longer run of the VBA, written only when it is
/// asked for by name.
#[test]
fn a_longer_file_of_cases_is_written_when_asked_for() {
    let (Some(times), Some(path)) = (
        std::env::var("FRAZARO_DIFF_CASES")
            .ok()
            .and_then(|n| n.parse::<u64>().ok()),
        std::env::var_os("FRAZARO_DIFF_CASES_OUT"),
    ) else {
        return;
    };
    std::fs::write(path, cases_text(times)).expect("the longer file is written");
}
