//! `frazaro diff <old.xlsx> <new.xlsx>` (PORT.8, slice 8c): two workbooks'
//! files read through the one reader and compared, printed as the `changed`
//! relation of `REFLECT` (docs/SINGULARITY.md, Stage 0.3; the roadmap's
//! `AXM.11`, whose `changed(addr, old, new)` from a saved copy or another
//! file this is, with no host on the machine).
//!
//! Sheets are matched by name without case, as Excel names them; a sheet in
//! one file alone is reported and never matched, so a renamed sheet is a
//! removal and an addition, as `AXM.11` says, and its cells are not listed.
//! Names and Tables, which share one namespace in a workbook, are matched by
//! name without case; the cells of matched sheets by address. Each other
//! difference is one row, `(changed "<key>" <old> <new>)`, the key in the
//! spelling the `refers` relation uses for its second field (`Model!B3`;
//! `Rate` or `Model!Local` for a name as its `name` row spells it; `Sales`
//! for a Table), so that `cause` (`AXM.11`'s three rules) joins `changed` to
//! `refers` with no parser: a repointed name is a changed precedent of every
//! formula that refers to it. A side is `blank` where the file holds nothing,
//! a value as a `cell` row prints it, `(formula "=…")` for a formula with no
//! cached value, or `(formula "=…" <value>)` with one; a name's side is its
//! refers-to text, a Table's its sheet and range as `Data!A1:B5`. A cell is
//! changed when its formula's text or its value differs; numbers compare as
//! numbers (`800` and `800.0` are one value, since a writer other than Excel
//! spells a float with its point), every other value by kind and text.
//!
//! The fixed order, which makes the text a golden: the sheets in one file
//! alone, removed (the old file's tab order) then added (the new file's),
//! then the matched sheets whose state changed, in the new file's tab order;
//! then the names and Tables sorted by key without case; then sheet by sheet
//! in the new file's tab order, its rows removed and added, its columns
//! removed and added, and cell by cell in document order.
//!
//! Rows and columns are found before they are compared (PORT.19, slice 2;
//! `align.rs`): a row inserted is `(row-added "<sheet>" <row>)`, its number the
//! new file's, a row deleted `(row-removed "<sheet>" <row>)`, its number the
//! old file's, a column the same by its letters. What an added one holds
//! follows in its places among the sheet's cells, each a `changed` row from
//! `blank`, since it is what a person typed; what a removed one held is not
//! listed, because no address of the new file names it, and the old file's
//! relations have it. What moved with it is no change: a cell
//! is compared with the one it was, its key the new file's address, and an
//! old formula, name or Table is read, and printed, as Excel would have
//! rewritten it. So two texts that differ are an edit, a formula left alone
//! whose result moved is one text with two values, and one that a program
//! left behind when it put a row in shows the text it should have had. Only
//! a formula that named something deleted is printed as the old file holds
//! it, since `#REF!` would not say what went. A sheet is compared so only
//! where that says less than comparing it by address, a row or column in one
//! file alone weighed as the cells it holds and one more, so that an answer
//! never wins by leaving out what a person typed or deleted; a sheet sorted
//! or replaced is compared by address.
//!
//! The reader streams one pair of sheets at a time: both sheets' cells are
//! held while they are compared and dropped before the next pair, so what is
//! held is two sheets and, between finding the rows and comparing them, at
//! most `HELD` cells more.

use std::collections::{BTreeMap, HashMap};

use super::align::{self, Axis, Moves};
use super::print::datum;
use super::{sheet_prefix, Row, Sink, Source, Value, Visibility};
use crate::form::Form;
use crate::intrinsics::fold;
use crate::messages::Refusal;
use crate::printer::write_datum;
use crate::sheet::{cell_ref, column_letters, parse_a1_range, MAX_COLUMN, MAX_ROW};

fn quoted(s: &str) -> String {
    write_datum(&Form::string(s))
}

/// One row of the difference between two workbooks.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Change<'r> {
    /// A sheet of the old file with no sheet of that name in the new.
    SheetRemoved { name: &'r str, state: Visibility },
    /// A sheet of the new file with no sheet of that name in the old.
    SheetAdded { name: &'r str, state: Visibility },
    /// A matched sheet whose state differs.
    SheetChanged {
        name: &'r str,
        old: Visibility,
        new: Visibility,
    },
    /// `(row-removed "<sheet>" <row>)`: a row of the old file's sheet with no
    /// row of the new file's, by its number in the old.
    RowRemoved { sheet: &'r str, row: u32 },
    /// `(row-added "<sheet>" <row>)`: a row of the new file's sheet above
    /// which, or below which, the old file's moved, by its number in the new.
    RowAdded { sheet: &'r str, row: u32 },
    /// `(column-removed "<sheet>" "<letters>")`, as a row.
    ColumnRemoved { sheet: &'r str, column: u32 },
    /// `(column-added "<sheet>" "<letters>")`, as a row.
    ColumnAdded { sheet: &'r str, column: u32 },
    /// `(changed "<key>" <old> <new>)`: a cell, a name or a Table, each side
    /// already spelled as its datum.
    Changed {
        key: &'r str,
        old: &'r str,
        new: &'r str,
    },
}

/// Where the rows go as the comparison finds them.
pub trait ChangeSink {
    fn change(&mut self, change: &Change<'_>);
}

/// A sink that keeps nothing, for `--counts`.
pub struct Discard;

impl ChangeSink for Discard {
    fn change(&mut self, _change: &Change<'_>) {}
}

/// A sink that holds the lines as one text, each ending in a line feed.
#[derive(Default)]
pub struct Lines {
    pub out: String,
}

impl ChangeSink for Lines {
    fn change(&mut self, change: &Change<'_>) {
        self.out.push_str(&line(change));
        self.out.push('\n');
    }
}

/// One row as its line, without the line break.
pub fn line(change: &Change<'_>) -> String {
    match change {
        Change::SheetRemoved { name, state } => {
            format!("(sheet-removed {} {})", quoted(name), state.word())
        }
        Change::SheetAdded { name, state } => {
            format!("(sheet-added {} {})", quoted(name), state.word())
        }
        Change::SheetChanged { name, old, new } => format!(
            "(sheet-changed {} {} {})",
            quoted(name),
            old.word(),
            new.word()
        ),
        Change::RowRemoved { sheet, row } => format!("(row-removed {} {row})", quoted(sheet)),
        Change::RowAdded { sheet, row } => format!("(row-added {} {row})", quoted(sheet)),
        Change::ColumnRemoved { sheet, column } => format!(
            "(column-removed {} {})",
            quoted(sheet),
            quoted(&column_letters(*column))
        ),
        Change::ColumnAdded { sheet, column } => format!(
            "(column-added {} {})",
            quoted(sheet),
            quoted(&column_letters(*column))
        ),
        Change::Changed { key, old, new } => format!("(changed {} {} {})", quoted(key), old, new),
    }
}

/// What the comparison counted.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct DiffStats {
    pub sheets_removed: u64,
    pub sheets_added: u64,
    pub sheets_changed: u64,
    /// Names whose refers-to differs, or in one file alone.
    pub names: u64,
    /// Tables whose sheet or range differs, or in one file alone.
    pub tables: u64,
    /// Rows of matched sheets in the old file alone, and in the new alone.
    pub rows_removed: u64,
    pub rows_added: u64,
    /// Columns, the same.
    pub columns_removed: u64,
    pub columns_added: u64,
    /// Cells of matched sheets whose formula or value differs, those of an
    /// added row or column among them.
    pub cells: u64,
    /// Cells compared: those either file holds on the matched sheets, but
    /// for the rows and columns the old file holds alone.
    pub compared: u64,
}

impl DiffStats {
    /// The counts a door prints with `--counts`, before its times.
    pub fn line(&self) -> String {
        format!(
            "sheets-removed {} sheets-added {} sheets-changed {} names {} tables {} rows-removed {} rows-added {} columns-removed {} columns-added {} cells {} compared {}",
            self.sheets_removed,
            self.sheets_added,
            self.sheets_changed,
            self.names,
            self.tables,
            self.rows_removed,
            self.rows_added,
            self.columns_removed,
            self.columns_added,
            self.cells,
            self.compared
        )
    }

    /// Whether any row was found.
    pub fn differ(&self) -> bool {
        self.sheets_removed
            + self.sheets_added
            + self.sheets_changed
            + self.names
            + self.tables
            + self.rows_removed
            + self.rows_added
            + self.columns_removed
            + self.columns_added
            + self.cells
            > 0
    }
}

/// A cell as one file holds it.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
struct CellState {
    value: Option<Value>,
    formula: Option<String>,
}

/// One sheet's cells by (row, column): the sink its walk fills.
#[derive(Default)]
struct SheetCells {
    cells: BTreeMap<(u32, u32), CellState>,
}

impl Sink for SheetCells {
    fn row(&mut self, row: &Row<'_>) {
        match row {
            Row::Cell { addr, value, .. } => {
                if let Some(a) = parse_a1_range(addr) {
                    self.cells.entry((a.top, a.left)).or_default().value = Some((*value).clone());
                }
            }
            Row::Formula { addr, text, .. } => {
                if let Some(a) = parse_a1_range(addr) {
                    self.cells.entry((a.top, a.left)).or_default().formula =
                        Some((*text).to_string());
                }
            }
            _ => {}
        }
    }
}

/// Two numbers are one value when both parse and are equal; every other
/// value compares by kind and text.
fn same_value(a: &Value, b: &Value) -> bool {
    match (a, b) {
        (Value::Number(x), Value::Number(y)) => match (x.parse::<f64>(), y.parse::<f64>()) {
            (Ok(p), Ok(q)) => p == q,
            _ => x == y,
        },
        _ => a == b,
    }
}

fn same_held(a: &Option<Value>, b: &Option<Value>) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(x), Some(y)) => same_value(x, y),
        _ => false,
    }
}

/// Which sheets' rows or columns moved, by their name without case.
type Moved<'m> = HashMap<String, &'m Moves>;

/// An old formula's text as it reads once the rows and columns have moved;
/// `None` where nothing it names did.
fn formula_moved(text: &str, home: Option<&Moves>, moved: &Moved<'_>) -> Option<String> {
    if home.is_none() && (moved.is_empty() || !text.contains('!')) {
        return None;
    }
    align::moved_formula(text, |sheet| {
        if sheet.is_empty() {
            home
        } else {
            moved.get(&fold(sheet)).copied()
        }
    })
}

/// Whether a cell holds what it held: `home` is its own sheet's moves,
/// `None` where the sheet is still.
fn same_cell(
    a: Option<&CellState>,
    b: Option<&CellState>,
    home: Option<&Moves>,
    moved: &Moved<'_>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            same_held(&a.value, &b.value)
                && match (&a.formula, &b.formula) {
                    (Some(x), Some(y)) => match formula_moved(x, home, moved) {
                        Some(x) => x == *y,
                        None => x == y,
                    },
                    (None, None) => true,
                    _ => false,
                }
        }
        _ => false,
    }
}

/// An old text as a row prints it: as it reads once the rows and columns
/// have moved, but as the old file holds it where what it named was deleted.
fn told(text: &str, home: Option<&Moves>, moved: &Moved<'_>) -> Option<String> {
    let broken = |s: &str| s.matches("#REF!").count();
    formula_moved(text, home, moved).filter(|m| broken(m) == broken(text))
}

/// A cell of either version by where it stands in the new, and what each
/// holds there.
type Pair<'c> = ((u32, u32), Option<&'c CellState>, Option<&'c CellState>);

/// Two versions of a sheet cell by cell in document order, each old cell
/// beside the one it became; a cell of a row or column put in stands beside
/// nothing, and those of one taken out are passed over.
fn each_pair<'c>(
    before: &'c SheetCells,
    after: &'c SheetCells,
    moves: &'c Moves,
) -> impl Iterator<Item = Pair<'c>> {
    // Rows and columns keep their order, so both run in document order.
    let mut old = before
        .cells
        .iter()
        .filter_map(|(&(r, c), s)| moves.cell(r, c).map(|at| (at, s)))
        .peekable();
    let mut new = after.cells.iter().map(|(&at, s)| (at, s)).peekable();
    std::iter::from_fn(move || {
        let at = match (old.peek(), new.peek()) {
            (None, None) => return None,
            (Some(a), None) => a.0,
            (None, Some(b)) => b.0,
            (Some(a), Some(b)) => a.0.min(b.0),
        };
        Some((
            at,
            old.next_if(|a| a.0 == at).map(|a| a.1),
            new.next_if(|b| b.0 == at).map(|b| b.1),
        ))
    })
}

/// How much an answer has to say of a sheet: a row for each cell changed,
/// those of a row or column put in among them, and for each one taken out the
/// cells it held, and one more for each put in or taken out.
fn weight(before: &SheetCells, after: &SheetCells, moves: &Moves, own: &str) -> usize {
    let home = (!moves.is_still()).then_some(moves);
    let moved: Moved<'_> = home.map(|m| (fold(own), m)).into_iter().collect();
    let changed = each_pair(before, after, moves)
        .filter(|(_, a, b)| !same_cell(*a, *b, home, &moved))
        .count();
    let alone = if moves.is_still() {
        0
    } else {
        moves.rows.removed().len()
            + moves.rows.added().len()
            + moves.columns.removed().len()
            + moves.columns.added().len()
            + before
                .cells
                .keys()
                .filter(|&&(r, c)| moves.cell(r, c).is_none())
                .count()
    };
    changed + alone
}

/// Where a sheet's rows and columns went, found where that says less than
/// comparing by address does, and still everywhere else.
fn moves_between(before: &SheetCells, after: &SheetCells, own: &str) -> Moves {
    let still = Moves::still();
    let none = Moved::new();
    // What a person changed, and not what recalculation did: one such cell
    // or none, and no row moved.
    let edits = each_pair(before, after, &still)
        .filter(|(_, a, b)| {
            let recalculated = matches!((a, b), (Some(CellState { formula: Some(x), .. }),
                Some(CellState { formula: Some(y), .. })) if x == y);
            !recalculated && !same_cell(*a, *b, None, &none)
        })
        .take(2)
        .count();
    if edits < 2 {
        return still;
    }
    let held = |s: &SheetCells| -> Vec<(u32, u32, u64)> {
        s.cells
            .iter()
            .map(|(&(r, c), cell)| (r, c, content(cell)))
            .collect()
    };
    let (old, new) = (held(before), held(after));
    let both = align::align(&old, &new);
    let mut ways = Vec::new();
    if !both.rows.is_still() && !both.columns.is_still() {
        ways.push(Moves {
            rows: align::align_rows(&old, &new),
            columns: Axis::still(MAX_COLUMN),
        });
        ways.push(Moves {
            rows: Axis::still(MAX_ROW),
            columns: both.columns.clone(),
        });
    }
    ways.push(both);
    let mut best = (weight(before, after, &still, own), still);
    for way in ways {
        if !way.is_still() {
            let w = weight(before, after, &way, own);
            if w < best.0 {
                best = (w, way);
            }
        }
    }
    best.1
}

/// A number standing for what a cell holds that an insertion leaves alone:
/// a formula's text less its references, or the constant. Its units are a
/// word for the kind and then the text in UTF-16, a number its 64 bits from
/// the highest 16 down, so that the add-in's VBA, which has a text in UTF-16
/// and a number as a double, computes the same number (`AXM.11`).
fn content(cell: &CellState) -> u64 {
    let of =
        |kind: u16, text: &str| align::number_of(std::iter::once(kind).chain(text.encode_utf16()));
    match (&cell.formula, &cell.value) {
        (Some(text), _) => of(0, &align::skeleton(text)),
        (None, Some(Value::Number(n))) => match n.parse::<f64>() {
            // 0 and -0 are one value, as they compare.
            Ok(x) => {
                let bits = (x + 0.0).to_bits();
                let units = [48, 32, 16, 0].map(|shift| (bits >> shift) as u16);
                align::number_of(std::iter::once(1).chain(units))
            }
            Err(_) => of(2, n),
        },
        (None, Some(v)) => of(3, &datum(v)),
        (None, None) => of(4, ""),
    }
}

/// A cell's side as its datum: `blank`, the value, `(formula "=…")` or
/// `(formula "=…" <value>)`.
fn side(state: Option<&CellState>) -> String {
    match state {
        Some(CellState {
            value,
            formula: Some(text),
        }) => match value {
            Some(v) => format!("(formula {} {})", quoted(text), datum(v)),
            None => format!("(formula {})", quoted(text)),
        },
        Some(CellState {
            value: Some(v),
            formula: None,
        }) => datum(v),
        _ => "blank".to_string(),
    }
}

/// A name's or a Table's side: its text quoted, or `blank`.
fn text_side(text: Option<&str>) -> String {
    match text {
        Some(t) => quoted(t),
        None => "blank".to_string(),
    }
}

/// What two files say about one name or Table.
#[derive(Default)]
struct Sides {
    /// The key as the new file spells it, or the old file when the new has none.
    key: String,
    old: Option<String>,
    new: Option<String>,
    table: bool,
}

/// The difference between two opened workbooks, in either format, to the
/// sink in the fixed order; what was counted comes back. A refusal from
/// either file's walk ends the comparison, the rows before it standing.
pub fn diff(
    old: &dyn Source,
    new: &dyn Source,
    sink: &mut dyn ChangeSink,
) -> Result<DiffStats, Refusal> {
    compare(old, new, false, sink)
}

/// The same with every cell compared with the one at its own address, no
/// row or column looked for: what `diff` answered before PORT.19.
pub fn diff_by_address(
    old: &dyn Source,
    new: &dyn Source,
    sink: &mut dyn ChangeSink,
) -> Result<DiffStats, Refusal> {
    compare(old, new, true, sink)
}

/// How many cells of sheets already read are kept for the comparison, both
/// files' together: a pair of sheets past it is read again.
const HELD: usize = 1 << 20;

/// The two versions of one sheet, read.
fn read_pair(
    old: &dyn Source,
    i: usize,
    new: &dyn Source,
    j: usize,
) -> Result<(SheetCells, SheetCells), Refusal> {
    let mut before = SheetCells::default();
    old.walk_sheet(i, &mut before)?;
    let mut after = SheetCells::default();
    new.walk_sheet(j, &mut after)?;
    Ok((before, after))
}

fn compare(
    old: &dyn Source,
    new: &dyn Source,
    by_address: bool,
    sink: &mut dyn ChangeSink,
) -> Result<DiffStats, Refusal> {
    let mut stats = DiffStats::default();
    let old_sheets = old.sheets();
    let new_sheets = new.sheets();
    // Each new sheet's match in the old file, by name without case.
    let matched: Vec<Option<usize>> = new_sheets
        .iter()
        .map(|s| {
            let wanted = fold(&s.name);
            old_sheets.iter().position(|o| fold(&o.name) == wanted)
        })
        .collect();
    for (i, s) in old_sheets.iter().enumerate() {
        if !matched.contains(&Some(i)) {
            stats.sheets_removed += 1;
            sink.change(&Change::SheetRemoved {
                name: &s.name,
                state: s.visibility,
            });
        }
    }
    for (j, s) in new_sheets.iter().enumerate() {
        if matched[j].is_none() {
            stats.sheets_added += 1;
            sink.change(&Change::SheetAdded {
                name: &s.name,
                state: s.visibility,
            });
        }
    }
    for (j, s) in new_sheets.iter().enumerate() {
        if let Some(i) = matched[j] {
            if old_sheets[i].visibility != s.visibility {
                stats.sheets_changed += 1;
                sink.change(&Change::SheetChanged {
                    name: &s.name,
                    old: old_sheets[i].visibility,
                    new: s.visibility,
                });
            }
        }
    }
    // Where the rows and columns of each matched sheet went, every sheet
    // before the first row that depends on one: a name, or another sheet's
    // formula, may refer to a sheet that moved. A sheet that does not read
    // ends the search and nothing moved; the comparison below meets the same
    // refusal after the rows that stand before it.
    let mut moves: Vec<Moves> = new_sheets.iter().map(|_| Moves::still()).collect();
    let mut read: Vec<Option<(SheetCells, SheetCells)>> = new_sheets.iter().map(|_| None).collect();
    let mut held = 0;
    if !by_address {
        for (j, s) in new_sheets.iter().enumerate() {
            let Some(i) = matched[j] else {
                continue;
            };
            let Ok(pair) = read_pair(old, i, new, j) else {
                moves.iter_mut().for_each(|m| *m = Moves::still());
                break;
            };
            moves[j] = moves_between(&pair.0, &pair.1, &s.name);
            let cells = pair.0.cells.len() + pair.1.cells.len();
            if held + cells <= HELD {
                held += cells;
                read[j] = Some(pair);
            }
        }
    }
    let moved: Moved<'_> = new_sheets
        .iter()
        .zip(&moves)
        .filter(|(_, m)| !m.is_still())
        .map(|(s, m)| (fold(&s.name), m))
        .collect();
    // Names and Tables: one namespace, keyed by name without case; the old
    // file first, so that the new file's spelling of a key wins.
    let mut keyed: BTreeMap<String, Sides> = BTreeMap::new();
    for (package, is_new) in [(old, false), (new, true)] {
        for n in package.names().iter().filter(|n| !n.placeholder) {
            let key = package.printed_name(n);
            let e = keyed.entry(fold(&key)).or_default();
            e.key = key;
            if is_new {
                e.new = Some(n.refers_to.clone());
            } else {
                e.old = Some(n.refers_to.clone());
            }
        }
        for t in package.tables() {
            let place = format!(
                "{}!{}",
                sheet_prefix(&package.sheets()[t.sheet].name),
                t.range
            );
            let e = keyed.entry(fold(&t.name)).or_default();
            e.key = t.name.clone();
            e.table = true;
            if is_new {
                e.new = Some(place);
            } else {
                e.old = Some(place);
            }
        }
    }
    for sides in keyed.values() {
        let as_moved = sides
            .old
            .as_deref()
            .and_then(|text| formula_moved(text, None, &moved));
        if as_moved.as_deref().or(sides.old.as_deref()) != sides.new.as_deref() {
            if sides.table {
                stats.tables += 1;
            } else {
                stats.names += 1;
            }
            let as_told = sides
                .old
                .as_deref()
                .and_then(|text| told(text, None, &moved));
            sink.change(&Change::Changed {
                key: &sides.key,
                old: &text_side(as_told.as_deref().or(sides.old.as_deref())),
                new: &text_side(sides.new.as_deref()),
            });
        }
    }
    // The cells, one matched pair of sheets at a time.
    for (j, s) in new_sheets.iter().enumerate() {
        let Some(i) = matched[j] else {
            continue;
        };
        let (before, after) = match read[j].take() {
            Some(pair) => pair,
            None => read_pair(old, i, new, j)?,
        };
        let home = Some(&moves[j]).filter(|m| !m.is_still());
        if let Some(m) = home {
            let sheet = &s.name;
            for row in m.rows.removed() {
                stats.rows_removed += 1;
                sink.change(&Change::RowRemoved { sheet, row });
            }
            for row in m.rows.added() {
                stats.rows_added += 1;
                sink.change(&Change::RowAdded { sheet, row });
            }
            for column in m.columns.removed() {
                stats.columns_removed += 1;
                sink.change(&Change::ColumnRemoved { sheet, column });
            }
            for column in m.columns.added() {
                stats.columns_added += 1;
                sink.change(&Change::ColumnAdded { sheet, column });
            }
        }
        let prefix = sheet_prefix(&s.name);
        for ((row, col), a, b) in each_pair(&before, &after, &moves[j]) {
            stats.compared += 1;
            if same_cell(a, b, home, &moved) {
                continue;
            }
            stats.cells += 1;
            let key = format!("{prefix}!{}", cell_ref(row, col));
            let as_told = a.and_then(|a| {
                let formula = told(a.formula.as_deref()?, home, &moved)?;
                Some(CellState {
                    value: a.value.clone(),
                    formula: Some(formula),
                })
            });
            sink.change(&Change::Changed {
                key: &key,
                old: &side(as_told.as_ref().or(a)),
                new: &side(b),
            });
        }
    }
    Ok(stats)
}

/// The whole difference as text, one row a line in the fixed order: the
/// API's surface, the tests' and a door's that holds the text. Each label is
/// what a refusal calls its file.
pub fn diff_text(
    old_bytes: &[u8],
    old_label: &str,
    new_bytes: &[u8],
    new_label: &str,
) -> Result<String, Refusal> {
    let old = super::open(old_bytes, old_label)?;
    let new = super::open(new_bytes, new_label)?;
    let mut lines = Lines::default();
    diff(old.as_ref(), new.as_ref(), &mut lines)?;
    Ok(lines.out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::reflect::ooxml::Package;
    use crate::sheet::zip;

    const NS: &str = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// A package of three sheets, two names and one Table on the first
    /// sheet, whose cells and the Table's range the caller gives.
    fn package_bytes(sheets: &str, names: &str, model_rows: &str, table_ref: &str) -> Vec<u8> {
        let parts: Vec<(String, Vec<u8>)> = vec![
            (
                "xl/workbook.xml".to_string(),
                format!("<workbook {NS}><sheets>{sheets}</sheets><definedNames>{names}</definedNames></workbook>").into_bytes(),
            ),
            (
                "xl/_rels/workbook.xml.rels".to_string(),
                format!("<Relationships><Relationship Id=\"rId1\" Type=\"{REL}/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{REL}/worksheet\" Target=\"worksheets/sheet2.xml\"/><Relationship Id=\"rId3\" Type=\"{REL}/worksheet\" Target=\"worksheets/sheet3.xml\"/></Relationships>").into_bytes(),
            ),
            (
                "xl/worksheets/sheet1.xml".to_string(),
                format!("<worksheet {NS}><sheetData><row r=\"1\">{model_rows}</row></sheetData><tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts></worksheet>").into_bytes(),
            ),
            (
                "xl/worksheets/_rels/sheet1.xml.rels".to_string(),
                format!("<Relationships><Relationship Id=\"rId1\" Type=\"{REL}/table\" Target=\"../tables/table1.xml\"/></Relationships>").into_bytes(),
            ),
            (
                "xl/worksheets/sheet2.xml".to_string(),
                format!("<worksheet {NS}><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>").into_bytes(),
            ),
            (
                "xl/worksheets/sheet3.xml".to_string(),
                format!("<worksheet {NS}><sheetData><row r=\"1\"><c r=\"A1\"><v>2</v></c></row></sheetData></worksheet>").into_bytes(),
            ),
            (
                "xl/tables/table1.xml".to_string(),
                format!("<table {NS} id=\"1\" name=\"T\" displayName=\"T\" ref=\"{table_ref}\"><tableColumns count=\"2\"><tableColumn id=\"1\" name=\"Item\"/><tableColumn id=\"2\" name=\"Amount\"/></tableColumns></table>").into_bytes(),
            ),
        ];
        zip::write_stored(&parts).unwrap()
    }

    fn old_bytes() -> Vec<u8> {
        package_bytes(
            "<sheet name=\"Model\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"Gone\" sheetId=\"2\" state=\"hidden\" r:id=\"rId2\"/><sheet name=\"Shy\" sheetId=\"3\" r:id=\"rId3\"/>",
            "<definedName name=\"Rate\">Model!$B$2</definedName><definedName name=\"Old\">1</definedName>",
            concat!(
                "<c r=\"A1\"><v>1200</v></c><c r=\"B1\"><v>800</v></c>",
                "<c r=\"C1\"><f>A1-B1</f><v>400</v></c><c r=\"D1\"><f>A1*2</f><v>2400</v></c>",
                "<c r=\"E1\" t=\"inlineStr\"><is><t>x</t></is></c><c r=\"F1\" t=\"b\"><v>1</v></c>",
                "<c r=\"G1\"><v>5</v></c>"
            ),
            "A1:B2",
        )
    }

    fn new_bytes() -> Vec<u8> {
        package_bytes(
            "<sheet name=\"model\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"Shy\" sheetId=\"2\" state=\"hidden\" r:id=\"rId2\"/><sheet name=\"Added\" sheetId=\"3\" r:id=\"rId3\"/>",
            "<definedName name=\"RATE\">Model!$B$3</definedName><definedName name=\"New\">2</definedName>",
            concat!(
                "<c r=\"A1\"><v>1300</v></c><c r=\"B1\"><v>800.0</v></c>",
                "<c r=\"C1\"><v>500</v></c><c r=\"D1\"><f>A1*2</f><v>2600</v></c>",
                "<c r=\"E1\" t=\"inlineStr\"><is><t>y</t></is></c><c r=\"F1\" t=\"b\"><v>0</v></c>",
                "<c r=\"H1\"><v>7</v></c>"
            ),
            "A1:B3",
        )
    }

    #[test]
    fn every_kind_of_change_is_one_row_in_the_fixed_order() {
        let old = old_bytes();
        let new = new_bytes();
        let got = diff_text(&old, "old.xlsx", &new, "new.xlsx").unwrap();
        let want = concat!(
            "(sheet-removed \"Gone\" hidden)\n",
            "(sheet-added \"Added\" visible)\n",
            "(sheet-changed \"Shy\" visible hidden)\n",
            "(changed \"New\" blank \"2\")\n",
            "(changed \"Old\" \"1\" blank)\n",
            "(changed \"RATE\" \"Model!$B$2\" \"Model!$B$3\")\n",
            "(changed \"T\" \"Model!A1:B2\" \"model!A1:B3\")\n",
            "(changed \"model!A1\" 1200 1300)\n",
            "(changed \"model!C1\" (formula \"=A1-B1\" 400) 500)\n",
            "(changed \"model!D1\" (formula \"=A1*2\" 2400) (formula \"=A1*2\" 2600))\n",
            "(changed \"model!E1\" \"x\" \"y\")\n",
            "(changed \"model!F1\" true false)\n",
            "(changed \"model!G1\" 5 blank)\n",
            "(changed \"model!H1\" blank 7)\n",
            // Shy is the third sheet of the old file and the second of the
            // new: matched by name, not by position, and its one cell differs.
            "(changed \"Shy!A1\" 2 1)\n",
        );
        assert_eq!(got, want);
        // B1: 800 and 800.0 are one value, so no row; the counts say so.
        let o = Package::open(&old, "old.xlsx").unwrap();
        let n = Package::open(&new, "new.xlsx").unwrap();
        let stats = diff(&o, &n, &mut Discard).unwrap();
        assert_eq!(
            stats,
            DiffStats {
                sheets_removed: 1,
                sheets_added: 1,
                sheets_changed: 1,
                names: 3,
                tables: 1,
                cells: 8,
                compared: 9,
                ..DiffStats::default()
            }
        );
        assert!(stats.differ());
        assert_eq!(
            stats.line(),
            "sheets-removed 1 sheets-added 1 sheets-changed 1 names 3 tables 1 rows-removed 0 rows-added 0 columns-removed 0 columns-added 0 cells 8 compared 9"
        );
    }

    #[test]
    fn a_file_against_itself_has_no_rows() {
        let old = old_bytes();
        assert_eq!(diff_text(&old, "a.xlsx", &old, "b.xlsx").unwrap(), "");
        let o = Package::open(&old, "a.xlsx").unwrap();
        let stats = diff(&o, &o, &mut Discard).unwrap();
        assert!(!stats.differ());
        assert_eq!(stats.compared, 9);
    }

    #[test]
    fn numbers_compare_as_numbers_and_the_rest_by_kind_and_text() {
        let n = |s: &str| Value::Number(s.to_string());
        assert!(same_value(&n("800"), &n("800.0")));
        assert!(same_value(&n("1E3"), &n("1000")));
        assert!(!same_value(&n("0.1"), &n("0.10000000000000002")));
        assert!(!same_value(&n("5"), &Value::Text("5".to_string())));
        assert!(!same_value(&n("1"), &Value::Bool(true)));
        assert!(same_value(
            &Value::Error("#N/A".to_string()),
            &Value::Error("#N/A".to_string())
        ));
        // A number the file spells in a way no float reads compares as text.
        assert!(!same_value(&n("1,5"), &n("1.5")));
        assert!(same_value(&n("1,5"), &n("1,5")));
    }

    #[test]
    fn each_row_prints_in_the_corpus_notation() {
        assert_eq!(
            line(&Change::SheetRemoved {
                name: "Q1 Data",
                state: Visibility::VeryHidden
            }),
            "(sheet-removed \"Q1 Data\" very-hidden)"
        );
        assert_eq!(
            line(&Change::SheetAdded {
                name: "It's",
                state: Visibility::Visible
            }),
            "(sheet-added \"It's\" visible)"
        );
        assert_eq!(
            line(&Change::SheetChanged {
                name: "Scratch",
                old: Visibility::Hidden,
                new: Visibility::Visible
            }),
            "(sheet-changed \"Scratch\" hidden visible)"
        );
        assert_eq!(
            line(&Change::Changed {
                key: "'Q1 Data'!B2",
                old: "blank",
                new: "(formula \"=1/0\" (error \"#DIV/0!\"))"
            }),
            "(changed \"'Q1 Data'!B2\" blank (formula \"=1/0\" (error \"#DIV/0!\")))"
        );
        assert_eq!(
            line(&Change::RowAdded {
                sheet: "Q1 Data",
                row: 11
            }),
            "(row-added \"Q1 Data\" 11)"
        );
        assert_eq!(
            line(&Change::RowRemoved {
                sheet: "Model",
                row: 14
            }),
            "(row-removed \"Model\" 14)"
        );
        assert_eq!(
            line(&Change::ColumnAdded {
                sheet: "Model",
                column: 28
            }),
            "(column-added \"Model\" \"AB\")"
        );
        assert_eq!(
            line(&Change::ColumnRemoved {
                sheet: "Model",
                column: 3
            }),
            "(column-removed \"Model\" \"C\")"
        );
        let blank = CellState::default();
        assert_eq!(side(None), "blank");
        assert_eq!(side(Some(&blank)), "blank");
        assert_eq!(
            side(Some(&CellState {
                value: Some(Value::Text("say \"hi\"".to_string())),
                formula: None
            })),
            "\"say \\\"hi\\\"\""
        );
        assert_eq!(
            side(Some(&CellState {
                value: None,
                formula: Some("=B2+B3".to_string())
            })),
            "(formula \"=B2+B3\")"
        );
        assert_eq!(text_side(Some("Data!A1:B4")), "\"Data!A1:B4\"");
        assert_eq!(text_side(None), "blank");
    }

    /// A workbook of a Ledger and a Summary that reads it, a name and a
    /// Table over the Ledger, its rows given as cells of text, number or
    /// formula with a value, `=text|value`.
    fn ledger(rows: &[&[&str]], summary: &str, total: &str, table: &str) -> Vec<u8> {
        let cell = |r: usize, c: usize, held: &str| {
            let at = cell_ref(r as u32 + 1, c as u32 + 1);
            if held.is_empty() {
                String::new()
            } else if let Some(f) = held.strip_prefix('=') {
                let (f, v) = f.split_once('|').unwrap();
                format!("<c r=\"{at}\"><f>{f}</f><v>{v}</v></c>")
            } else if held.parse::<f64>().is_ok() {
                format!("<c r=\"{at}\"><v>{held}</v></c>")
            } else {
                format!("<c r=\"{at}\" t=\"inlineStr\"><is><t>{held}</t></is></c>")
            }
        };
        let data: String = rows
            .iter()
            .enumerate()
            .map(|(r, cells)| {
                let cells: String = cells
                    .iter()
                    .enumerate()
                    .map(|(c, h)| cell(r, c, h))
                    .collect();
                format!("<row r=\"{}\">{cells}</row>", r + 1)
            })
            .collect();
        let parts: Vec<(String, Vec<u8>)> = [
            ("xl/workbook.xml", format!("<workbook {NS}><sheets><sheet name=\"Ledger\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"Summary\" sheetId=\"2\" r:id=\"rId2\"/></sheets><definedNames><definedName name=\"Total\">{total}</definedName></definedNames></workbook>")),
            ("xl/_rels/workbook.xml.rels", format!("<Relationships><Relationship Id=\"rId1\" Type=\"{REL}/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{REL}/worksheet\" Target=\"worksheets/sheet2.xml\"/></Relationships>")),
            ("xl/worksheets/sheet1.xml", format!("<worksheet {NS}><sheetData>{data}</sheetData><tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts></worksheet>")),
            ("xl/worksheets/_rels/sheet1.xml.rels", format!("<Relationships><Relationship Id=\"rId1\" Type=\"{REL}/table\" Target=\"../tables/table1.xml\"/></Relationships>")),
            ("xl/worksheets/sheet2.xml", format!("<worksheet {NS}><sheetData><row r=\"1\">{}</row></sheetData></worksheet>", cell(0, 0, summary))),
            ("xl/tables/table1.xml", format!("<table {NS} id=\"1\" name=\"Parts\" displayName=\"Parts\" ref=\"{table}\"><tableColumns count=\"1\"><tableColumn id=\"1\" name=\"Item\"/></tableColumns></table>")),
        ]
        .into_iter()
        .map(|(name, text)| (name.to_string(), text.into_bytes()))
        .collect();
        zip::write_stored(&parts).unwrap()
    }

    const PARTS: [&[&str]; 6] = [
        &["Item", "Qty", "Cost"],
        &["bolt", "4", "=B2*2|8"],
        &["nut", "9", "=B3*2|18"],
        &["gear", "2", "=B4*2|4"],
        &["cam", "7", "=B5*2|14"],
        &["Total", "", "=SUM(C2:C5)|44"],
    ];

    fn parts() -> Vec<u8> {
        ledger(&PARTS, "=Ledger!C6|44", "Ledger!$C$6", "A1:C5")
    }

    /// The Ledger with a belt put in as row 4, as Excel writes it.
    fn with_a_belt() -> Vec<u8> {
        ledger(
            &[
                PARTS[0],
                PARTS[1],
                PARTS[2],
                &["belt", "5", "=B4*2|10"],
                &["gear", "2", "=B5*2|4"],
                &["cam", "7", "=B6*2|14"],
                &["Total", "", "=SUM(C2:C6)|54"],
            ],
            "=Ledger!C7|54",
            "Ledger!$C$7",
            "A1:C6",
        )
    }

    fn rows(old: &[u8], new: &[u8]) -> String {
        diff_text(old, "old.xlsx", new, "new.xlsx").unwrap()
    }

    #[test]
    fn an_inserted_row_is_itself_and_what_it_holds_and_what_it_moved_is_none() {
        // The name, the Table, the Summary's formula and every formula below
        // moved with it; the total and its reader hold a new value.
        assert_eq!(
            rows(&parts(), &with_a_belt()),
            concat!(
                "(row-added \"Ledger\" 4)\n",
                "(changed \"Ledger!A4\" blank \"belt\")\n",
                "(changed \"Ledger!B4\" blank 5)\n",
                "(changed \"Ledger!C4\" blank (formula \"=B4*2\" 10))\n",
                "(changed \"Ledger!C7\" (formula \"=SUM(C2:C6)\" 44) (formula \"=SUM(C2:C6)\" 54))\n",
                "(changed \"Summary!A1\" (formula \"=Ledger!C7\" 44) (formula \"=Ledger!C7\" 54))\n",
            )
        );
        // Read the other way it is a row deleted, by its number in the old,
        // and no address of the new file says what it held.
        assert_eq!(
            rows(&with_a_belt(), &parts()),
            concat!(
                "(row-removed \"Ledger\" 4)\n",
                "(changed \"Ledger!C6\" (formula \"=SUM(C2:C5)\" 54) (formula \"=SUM(C2:C5)\" 44))\n",
                "(changed \"Summary!A1\" (formula \"=Ledger!C6\" 54) (formula \"=Ledger!C6\" 44))\n",
            )
        );
        let (old, new) = (parts(), with_a_belt());
        let o = Package::open(&old, "o").unwrap();
        let n = Package::open(&new, "n").unwrap();
        let stats = diff(&o, &n, &mut Discard).unwrap();
        assert_eq!(
            stats,
            DiffStats {
                rows_added: 1,
                cells: 5,
                compared: 21,
                ..DiffStats::default()
            }
        );
        // By address the same pair is every cell from the fourth row down,
        // the name and the Table.
        let stats = diff_by_address(&o, &n, &mut Discard).unwrap();
        assert_eq!((stats.names, stats.tables, stats.cells), (1, 1, 12));
        assert_eq!((stats.rows_added, stats.compared), (0, 21));
    }

    #[test]
    fn an_inserted_column_is_itself_and_what_it_holds() {
        let taxed: Vec<Vec<&str>> = [
            vec!["Item", "Tax", "Qty", "Cost"],
            vec!["bolt", "1", "4", "=C2*2|8"],
            vec!["nut", "1", "9", "=C3*2|18"],
            vec!["gear", "2", "2", "=C4*2|4"],
            vec!["cam", "1", "7", "=C5*2|14"],
            vec!["Total", "", "", "=SUM(D2:D5)|44"],
        ]
        .to_vec();
        let taxed: Vec<&[&str]> = taxed.iter().map(Vec::as_slice).collect();
        let new = ledger(&taxed, "=Ledger!D6|44", "Ledger!$D$6", "A1:D5");
        assert_eq!(
            rows(&parts(), &new),
            concat!(
                "(column-added \"Ledger\" \"B\")\n",
                "(changed \"Ledger!B1\" blank \"Tax\")\n",
                "(changed \"Ledger!B2\" blank 1)\n",
                "(changed \"Ledger!B3\" blank 1)\n",
                "(changed \"Ledger!B4\" blank 2)\n",
                "(changed \"Ledger!B5\" blank 1)\n",
            )
        );
        assert_eq!(rows(&new, &parts()), "(column-removed \"Ledger\" \"B\")\n");
    }

    #[test]
    fn a_formula_left_behind_by_an_insertion_is_a_change() {
        // Put in by a program that does not move formulas: each still says
        // what it said, which is now another row, and each row shows the
        // text it should have had beside the one it has.
        let new = ledger(
            &[
                PARTS[0],
                PARTS[1],
                PARTS[2],
                &["belt", "5", "=B4*2|10"],
                &["gear", "2", "=B4*2|4"],
                &["cam", "7", "=B5*2|14"],
                &["Total", "", "=SUM(C2:C5)|44"],
            ],
            "=Ledger!C6|44",
            "Ledger!$C$6",
            "A1:C5",
        );
        assert_eq!(
            rows(&parts(), &new),
            concat!(
                "(changed \"Parts\" \"Ledger!A1:C6\" \"Ledger!A1:C5\")\n",
                "(changed \"Total\" \"Ledger!$C$7\" \"Ledger!$C$6\")\n",
                "(row-added \"Ledger\" 4)\n",
                "(changed \"Ledger!A4\" blank \"belt\")\n",
                "(changed \"Ledger!B4\" blank 5)\n",
                "(changed \"Ledger!C4\" blank (formula \"=B4*2\" 10))\n",
                "(changed \"Ledger!C5\" (formula \"=B5*2\" 4) (formula \"=B4*2\" 4))\n",
                "(changed \"Ledger!C6\" (formula \"=B6*2\" 14) (formula \"=B5*2\" 14))\n",
                "(changed \"Ledger!C7\" (formula \"=SUM(C2:C6)\" 44) (formula \"=SUM(C2:C5)\" 44))\n",
                "(changed \"Summary!A1\" (formula \"=Ledger!C7\" 44) (formula \"=Ledger!C6\" 44))\n",
            )
        );
    }

    #[test]
    fn a_formula_whose_row_was_deleted_shows_what_it_read() {
        let old = ledger(&PARTS, "=Ledger!B4|2", "1", "A1:C5");
        let new = ledger(
            &[
                PARTS[0],
                PARTS[1],
                PARTS[2],
                &["cam", "7", "=B4*2|14"],
                &["Total", "", "=SUM(C2:C4)|40"],
            ],
            "=Ledger!#REF!|0",
            "1",
            "A1:C4",
        );
        assert_eq!(
            rows(&old, &new),
            concat!(
                "(row-removed \"Ledger\" 4)\n",
                "(changed \"Ledger!C5\" (formula \"=SUM(C2:C4)\" 44) (formula \"=SUM(C2:C4)\" 40))\n",
                "(changed \"Summary!A1\" (formula \"=Ledger!B4\" 2) (formula \"=Ledger!#REF!\" 0))\n",
            )
        );
    }

    #[test]
    fn a_row_typed_under_the_last_is_cells_and_so_is_a_sorted_sheet() {
        let typed: Vec<&[&str]> = PARTS[..5]
            .iter()
            .copied()
            .chain([&["belt", "5"][..]])
            .collect();
        let old = ledger(&PARTS[..5], "", "1", "A1:C5");
        let new = ledger(&typed, "", "1", "A1:C5");
        assert_eq!(
            rows(&old, &new),
            "(changed \"Ledger!A6\" blank \"belt\")\n(changed \"Ledger!B6\" blank 5)\n"
        );
        let sorted = [PARTS[0], PARTS[4], PARTS[3], PARTS[2], PARTS[1]];
        let new = ledger(&sorted, "", "1", "A1:C5");
        let o = Package::open(&old, "o").unwrap();
        let n = Package::open(&new, "n").unwrap();
        let stats = diff(&o, &n, &mut Discard).unwrap();
        assert_eq!((stats.rows_added, stats.rows_removed), (0, 0));
        assert_eq!(stats, diff_by_address(&o, &n, &mut Discard).unwrap());
    }

    /// The treaty's oracle 9 (conformance/README.md, the amendment of
    /// 2026-10-04 for PORT.8 slice 8c): each pair's difference is its golden
    /// whole, line endings aside. The goldens are the core's own output,
    /// blessed by the owner reading both files in Excel; a deliberate change
    /// regenerates them with the door and raises the check's floors.
    #[test]
    fn the_diff_goldens_are_reproduced() {
        /// The old file's label and bytes, the new file's, and the golden.
        type Pair = (
            &'static str,
            &'static [u8],
            &'static str,
            &'static [u8],
            &'static str,
        );
        let rows: [Pair; 7] = [
            // The twin against Excel's save of it (8e): what Excel's own
            // ODF writing changes, and nothing else.
            (
                "scripts/reflect/opendocument.ods",
                include_bytes!("../../../scripts/reflect/opendocument.ods"),
                "scripts/reflect/opendocument_saved.ods",
                include_bytes!("../../../scripts/reflect/opendocument_saved.ods"),
                include_str!("../../../scripts/reflect/opendocument_opendocument_saved_diff.vla"),
            ),
            // The reader's fixture against its OpenDocument twin (8e): the
            // format gap itself, and nothing else.
            (
                "scripts/reflect/fixture.xlsx",
                include_bytes!("../../../scripts/reflect/fixture.xlsx"),
                "scripts/reflect/opendocument.ods",
                include_bytes!("../../../scripts/reflect/opendocument.ods"),
                include_str!("../../../scripts/reflect/fixture_opendocument_diff.vla"),
            ),
            // The first build golden against its Excel-saved copy: the five
            // cached values and the stamp's _xlfn._LONGTEXT rewrite.
            (
                "scripts/build/fixture_golden.xlsx",
                include_bytes!("../../../scripts/build/fixture_golden.xlsx"),
                "scripts/reflect/saved.xlsx",
                include_bytes!("../../../scripts/reflect/saved.xlsx"),
                include_str!("../../../scripts/reflect/build_fixture_saved_diff.vla"),
            ),
            // The model against the into golden built into it: what --into added.
            (
                "scripts/build/model.xlsx",
                include_bytes!("../../../scripts/build/model.xlsx"),
                "scripts/build/into_golden.xlsx",
                include_bytes!("../../../scripts/build/into_golden.xlsx"),
                include_str!("../../../scripts/reflect/model_into_diff.vla"),
            ),
            // The reader's fixture against its changed copy, every arm.
            (
                "scripts/reflect/fixture.xlsx",
                include_bytes!("../../../scripts/reflect/fixture.xlsx"),
                "scripts/reflect/changed.xlsx",
                include_bytes!("../../../scripts/reflect/changed.xlsx"),
                include_str!("../../../scripts/reflect/fixture_changed_diff.vla"),
            ),
            // The ledger against a save of it with two rows put in and one
            // taken out, and with a column put in (PORT.19, slice 2).
            (
                "scripts/reflect/ledger.xlsx",
                include_bytes!("../../../scripts/reflect/ledger.xlsx"),
                "scripts/reflect/ledger_rows.xlsx",
                include_bytes!("../../../scripts/reflect/ledger_rows.xlsx"),
                include_str!("../../../scripts/reflect/ledger_rows_diff.vla"),
            ),
            (
                "scripts/reflect/ledger.xlsx",
                include_bytes!("../../../scripts/reflect/ledger.xlsx"),
                "scripts/reflect/ledger_columns.xlsx",
                include_bytes!("../../../scripts/reflect/ledger_columns.xlsx"),
                include_str!("../../../scripts/reflect/ledger_columns_diff.vla"),
            ),
        ];
        for (old_label, old, new_label, new, golden) in rows {
            let got = diff_text(old, old_label, new, new_label).unwrap_or_else(|r| {
                panic!("{old_label} against {new_label} did not read: {}", r.text)
            });
            let want = golden.replace("\r\n", "\n");
            if got != want {
                let line = got
                    .lines()
                    .zip(want.lines())
                    .position(|(a, b)| a != b)
                    .map(|i| i + 1)
                    .unwrap_or(got.lines().count().min(want.lines().count()) + 1);
                panic!("{old_label} against {new_label}: the difference differs from the golden at line {line}");
            }
        }
    }

    #[test]
    fn a_number_s_units_are_its_bits_and_zero_has_one_sign() {
        let number = |text: &str| {
            content(&CellState {
                value: Some(Value::Number(text.into())),
                formula: None,
            })
        };
        assert_eq!(number("0"), 0xF300_E6C7_5B7A_BED0);
        assert_eq!(number("-0"), number("0"));
        assert_eq!(number("61"), 0x21D2_52D5_75D2_0574);
        assert_eq!(number("61.0"), number("61"));
        assert_eq!(number("0.1"), 0x561D_C750_F396_39E2);
        assert_eq!(number("-1234.5678"), 0x9EE6_6354_BB87_BDED);
        assert_eq!(number("5e-324"), 0x5D1D_C3E8_089E_458F);
        assert_eq!(number("1.7976931348623157e308"), 0x1A48_8BAE_6281_1B9D);
    }
}
