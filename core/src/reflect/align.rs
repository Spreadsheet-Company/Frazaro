//! Where each row and column of a sheet went, between two versions of it
//! (PORT.19, slice 2): what `frazaro diff` asks before it compares, so that
//! a row inserted in a list is one row of the answer and not a change to
//! every cell below it.
//!
//! Nothing in a file says that a row was inserted. It is read back from what
//! the two versions hold, in three steps. [`align`] finds the columns and
//! then the rows that stand in both, each reduced to what it holds, a
//! formula to its text with its references left out, since an insertion
//! moves those. [`Axis`] is the answer as runs: old rows `from..=to` now
//! begin at `new`; an old row in no run was removed, a new one that no run
//! reaches was added. [`Moves::formula`] rewrites an old formula's text as
//! Excel rewrites it when the same rows and columns are inserted and
//! deleted, so that a formula which only moved compares equal.
//!
//! A row is added only where what stood below it moved down: a row typed
//! under the last one is cells that were blank, and stays so in the answer.
//! Whether an alignment is used at all is the comparison's to decide
//! (`diff.rs`), which counts what each answer would have to say.

use std::collections::HashMap;

use crate::refers::{self, FormulaRef, Kind, Shape};
use crate::sheet::{column_letters, MAX_COLUMN, MAX_ROW};

// ---------------------------------------------------------------------
//  An axis: where rows went, or columns
// ---------------------------------------------------------------------

/// Old places `from..=to` now stand at `new..`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct Run {
    from: u32,
    to: u32,
    new: u32,
}

/// Where each place of one axis went: runs in order on both sides, the last
/// reaching the sheet's end.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Axis {
    runs: Vec<Run>,
    max: u32,
}

impl Axis {
    /// Nothing moved.
    pub fn still(max: u32) -> Axis {
        Axis {
            runs: vec![Run {
                from: 1,
                to: max,
                new: 1,
            }],
            max,
        }
    }

    pub fn is_still(&self) -> bool {
        self.runs.len() == 1 && self.runs[0].from == 1 && self.runs[0].new == 1
    }

    /// Where an old place stands now; `None` where it was removed, or pushed
    /// off the sheet.
    pub fn new_of(&self, old: u32) -> Option<u32> {
        let at = self.runs.partition_point(|r| r.to < old);
        let run = self.runs.get(at).filter(|r| r.from <= old)?;
        Some(run.new + (old - run.from)).filter(|&n| n <= self.max)
    }

    /// Where a new place stood; `None` where it was added.
    pub fn old_of(&self, new: u32) -> Option<u32> {
        let at = self.runs.partition_point(|r| r.new <= new);
        let run = self.runs.get(at.checked_sub(1)?)?;
        Some(run.from + (new - run.new)).filter(|&o| o <= run.to)
    }

    /// The old places removed, in order.
    pub fn removed(&self) -> Vec<u32> {
        let mut out = Vec::new();
        let mut next = 1;
        for r in &self.runs {
            out.extend(next..r.from);
            next = r.to.saturating_add(1);
        }
        out
    }

    /// The new places added, in order.
    pub fn added(&self) -> Vec<u32> {
        let mut out = Vec::new();
        let mut next = 1;
        for r in &self.runs {
            out.extend(next..r.new);
            next = r.new + (r.to - r.from) + 1;
        }
        out
    }

    /// An old span's ends now, as Excel moves a range: to the nearest of its
    /// places that still stand, so that what was inserted inside it is
    /// inside it and what was deleted at its edge is not; `None` where none
    /// stands.
    fn span(&self, lo: u32, hi: u32) -> Option<(u32, u32)> {
        let first = self.runs.iter().find(|r| r.to >= lo)?;
        let last = self.runs.iter().rev().find(|r| r.from <= hi)?;
        let (a, b) = (first.from.max(lo), last.to.min(hi));
        if a > b {
            return None;
        }
        // A whole column's `1` and last row stay what they are.
        let end = self.new_of(b).unwrap_or(self.max);
        Some((self.new_of(a)?, end))
    }

    /// The axis that pairs the places given, ascending on both sides, and
    /// between two of them as many of the places there as both hold:
    /// `held_old` and `held_new` say how much a place holds, so that an
    /// empty row is paired with an empty one where the choice is free.
    fn from_pairs(
        pairs: &[(u32, u32)],
        max: u32,
        held_old: &dyn Fn(u32) -> usize,
        held_new: &dyn Fn(u32) -> usize,
    ) -> Axis {
        let mut runs: Vec<Run> = Vec::new();
        let mut open = Run {
            from: 1,
            to: 0,
            new: 1,
        };
        for &(old, new) in pairs {
            let here = open.new + (old - open.from);
            if here == new {
                open.to = old;
                continue;
            }
            // The gap's places: `to` is the open run's last pair until the
            // run closes.
            let (a, b) = (open.to + 1, open.new + (open.to + 1 - open.from));
            let (gap_old, gap_new) = (old - a, new - b);
            let k = gap_old.min(gap_new);
            let top = split(
                k,
                gap_old,
                gap_new,
                |i| held_old(a + i),
                |j| held_new(b + j),
            );
            open.to = a + top - 1;
            if open.to >= open.from {
                runs.push(open);
            }
            let below = k - top;
            open = Run {
                from: old - below,
                to: old,
                new: new - below,
            };
        }
        open.to = max;
        runs.push(open);
        Axis { runs, max }
    }
}

/// How many of a gap's `k` pairs are taken from its top, the rest from its
/// bottom: the split that leaves the fewest cells to say, the most from the
/// top where it is even.
fn split(
    k: u32,
    gap_old: u32,
    gap_new: u32,
    held_old: impl Fn(u32) -> usize,
    held_new: impl Fn(u32) -> usize,
) -> u32 {
    /// A gap longer than this is paired from its top: it is empty rows.
    const LONG: u32 = 4096;
    if k == 0 || k > LONG {
        return k;
    }
    let pair = |i: u32, j: u32| held_old(i).max(held_new(j));
    // All from the bottom, then one more from the top at a time.
    let mut cost: usize = (0..k).map(|i| pair(gap_old - k + i, gap_new - k + i)).sum();
    let mut best = (cost, 0);
    for top in 1..=k {
        let i = top - 1;
        cost = cost + pair(i, i) - pair(gap_old - k + i, gap_new - k + i);
        if cost <= best.0 {
            best = (cost, top);
        }
    }
    best.1
}

// ---------------------------------------------------------------------
//  A sheet's moves, and a formula moved by them
// ---------------------------------------------------------------------

/// Where a sheet's rows and columns went.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Moves {
    pub rows: Axis,
    pub columns: Axis,
}

impl Moves {
    pub fn still() -> Moves {
        Moves {
            rows: Axis::still(MAX_ROW),
            columns: Axis::still(MAX_COLUMN),
        }
    }

    pub fn is_still(&self) -> bool {
        self.rows.is_still() && self.columns.is_still()
    }

    /// Where an old cell stands now.
    pub fn cell(&self, row: u32, column: u32) -> Option<(u32, u32)> {
        Some((self.rows.new_of(row)?, self.columns.new_of(column)?))
    }

    /// A reference's part with numbers as it reads once the rows and
    /// columns have moved, its marks kept; `#REF!` where nothing it named
    /// still stands.
    fn part(&self, r: &FormulaRef) -> String {
        let mark = |is_abs: bool| if is_abs { "$" } else { "" };
        // Both ends of a range moved together, each end given back to the
        // end that wrote it, so that a range written backwards stays so.
        let ends = |axis: &Axis, a: u32, b: u32| {
            axis.span(a.min(b), a.max(b))
                .map(|(x, y)| if a <= b { (x, y) } else { (y, x) })
        };
        let moved = match r.shape {
            Shape::Cell => self.cell(r.row1, r.col1).map(|(row, col)| {
                format!(
                    "{}{}{}{row}",
                    mark(r.col_abs1),
                    column_letters(col),
                    mark(r.row_abs1)
                )
            }),
            Shape::Range => ends(&self.rows, r.row1, r.row2)
                .zip(ends(&self.columns, r.col1, r.col2))
                .map(|((row1, row2), (col1, col2))| {
                    format!(
                        "{}{}{}{row1}:{}{}{}{row2}",
                        mark(r.col_abs1),
                        column_letters(col1),
                        mark(r.row_abs1),
                        mark(r.col_abs2),
                        column_letters(col2),
                        mark(r.row_abs2)
                    )
                }),
            Shape::Column => ends(&self.columns, r.col1, r.col2).map(|(a, b)| {
                format!(
                    "{}{}:{}{}",
                    mark(r.col_abs1),
                    column_letters(a),
                    mark(r.col_abs2),
                    column_letters(b)
                )
            }),
            Shape::Row => ends(&self.rows, r.row1, r.row2)
                .map(|(a, b)| format!("{}{a}:{}{b}", mark(r.row_abs1), mark(r.row_abs2))),
            Shape::None => None,
        };
        moved.unwrap_or_else(|| "#REF!".to_string())
    }
}

/// A formula's text as Excel rewrites it when the rows and columns of the
/// sheets it names move: `moves_of` answers a sheet's moves by its name, an
/// empty name the formula's own sheet, and `None` where the sheet is still.
/// `None` comes back where no reference is to a sheet that moved, the text
/// then being what it was. A span of sheets, another workbook's reference, a
/// Table's and a broken one stay as they stand.
pub fn moved_formula<'m>(
    text: &str,
    moves_of: impl Fn(&str) -> Option<&'m Moves>,
) -> Option<String> {
    let refs = refers::scan(text);
    let mut out: Option<String> = None;
    let mut chars: Vec<char> = Vec::new();
    let mut p = 0;
    for r in &refs {
        let moves_with_its_sheet = matches!(
            r.kind,
            Kind::Cell | Kind::Range | Kind::Column | Kind::Row | Kind::Spill
        ) && r.shape != Shape::None;
        if !moves_with_its_sheet {
            continue;
        }
        let Some(moves) = moves_of(&r.sheet_name) else {
            continue;
        };
        if out.is_none() {
            chars = text.chars().collect();
        }
        let out = out.get_or_insert_with(|| String::with_capacity(text.len() + 8));
        out.extend(chars[p..r.part_pos].iter());
        out.push_str(&moves.part(r));
        if r.kind == Kind::Spill {
            out.push('#');
        }
        p = r.pos + r.span;
    }
    let mut out = out?;
    out.extend(chars[p..].iter());
    Some(out)
}

/// A formula's text with the places its references name left out: what an
/// insertion does not change.
pub fn skeleton(text: &str) -> String {
    let refs = refers::scan(text);
    let chars: Vec<char> = text.chars().collect();
    let mut out = String::with_capacity(text.len());
    let mut p = 0;
    for r in refs.iter().filter(|r| r.shape != Shape::None) {
        out.extend(chars[p..r.part_pos].iter());
        out.push('\u{0}');
        p = r.pos + r.span;
    }
    out.extend(chars[p..].iter());
    out
}

// ---------------------------------------------------------------------
//  Finding what stands in both versions
// ---------------------------------------------------------------------

/// One row or one column that holds something: where it stands, and what its
/// cells hold, each by its place across and a number standing for what it
/// holds.
struct Line {
    at: u32,
    cells: Vec<(u32, u64)>,
    whole: u64,
}

/// The work a pair of stretches may cost when each of their lines is
/// compared with each: beyond it the stretch is left unpaired.
const PAIR_WORK: usize = 8_000_000;

/// Where the rows and columns of a sheet went, from the cells of both
/// versions as (row, column, a number standing for what the cell holds),
/// each in row order. Columns first, by how much of what one holds another
/// holds, whatever the rows did; then the rows, over the columns that stand
/// in both.
pub fn align(old: &[(u32, u32, u64)], new: &[(u32, u32, u64)]) -> Moves {
    let columns = align_columns(old, new);
    let in_both_old: Vec<(u32, u32, u64)> = old
        .iter()
        .filter_map(|&(r, c, h)| columns.new_of(c).map(|c| (r, c, h)))
        .collect();
    let in_both_new: Vec<(u32, u32, u64)> = new
        .iter()
        .filter(|&&(_, c, _)| columns.old_of(c).is_some())
        .copied()
        .collect();
    let rows = align_rows(&in_both_old, &in_both_new);
    Moves { rows, columns }
}

/// The rows alone, every column where it was: the second thing
/// `diff.rs` weighs when [`align`] moved both.
pub fn align_rows(old: &[(u32, u32, u64)], new: &[(u32, u32, u64)]) -> Axis {
    let lines = |cells: &[(u32, u32, u64)]| {
        let mut out: Vec<Line> = Vec::new();
        for &(r, c, h) in cells {
            match out.last_mut() {
                Some(l) if l.at == r => l.cells.push((c, h)),
                _ => out.push(Line {
                    at: r,
                    cells: vec![(c, h)],
                    whole: 0,
                }),
            }
        }
        for l in &mut out {
            // A row run together by `filter_map` is still in column order:
            // the axis keeps order.
            l.whole = hash_of(&l.cells);
        }
        out
    };
    let (a, b) = (lines(old), lines(new));
    let pairs = pair(&a, &b, &|x, y| shared(&x.cells, &y.cells));
    axis_of(&a, &b, &pairs, MAX_ROW)
}

/// The columns, by what they hold and not by the rows they hold it on.
fn align_columns(old: &[(u32, u32, u64)], new: &[(u32, u32, u64)]) -> Axis {
    /// How many of a column's contents stand for it: the smallest numbers,
    /// which are as good as any when the numbers are hashes, and the same
    /// ones for two columns that hold the same.
    const KEPT: usize = 64;
    let lines = |cells: &[(u32, u32, u64)]| {
        let mut by: HashMap<u32, Vec<u64>> = HashMap::new();
        for &(_, c, h) in cells {
            by.entry(c).or_default().push(h);
        }
        let mut out: Vec<Line> = by
            .into_iter()
            .map(|(at, held)| {
                let whole = hash_of(&held);
                let mut kept = held;
                kept.sort_unstable();
                kept.dedup();
                kept.truncate(KEPT);
                Line {
                    at,
                    cells: kept.into_iter().map(|h| (0, h)).collect(),
                    whole,
                }
            })
            .collect();
        out.sort_unstable_by_key(|l| l.at);
        out
    };
    let (a, b) = (lines(old), lines(new));
    let pairs = pair(&a, &b, &|x, y| shared(&x.cells, &y.cells));
    axis_of(&a, &b, &pairs, MAX_COLUMN)
}

fn axis_of(a: &[Line], b: &[Line], pairs: &[(usize, usize)], max: u32) -> Axis {
    let held = |lines: &[Line]| -> HashMap<u32, usize> {
        lines.iter().map(|l| (l.at, l.cells.len())).collect()
    };
    let (held_a, held_b) = (held(a), held(b));
    let places: Vec<(u32, u32)> = pairs.iter().map(|&(i, j)| (a[i].at, b[j].at)).collect();
    Axis::from_pairs(
        &places,
        max,
        &|r| held_a.get(&r).copied().unwrap_or(0),
        &|r| held_b.get(&r).copied().unwrap_or(0),
    )
}

/// How many contents two lines share, both in order.
fn shared(a: &[(u32, u64)], b: &[(u32, u64)]) -> usize {
    let (mut i, mut j, mut n) = (0, 0, 0);
    while i < a.len() && j < b.len() {
        match a[i].cmp(&b[j]) {
            std::cmp::Ordering::Equal => {
                n += 1;
                i += 1;
                j += 1;
            }
            // By place across: a place both hold differently is passed on
            // the side that is behind.
            std::cmp::Ordering::Less => i += 1,
            std::cmp::Ordering::Greater => j += 1,
        }
    }
    n
}

/// The lines that stand in both, as index pairs ascending on both sides:
/// those alike at the two ends; between them, those that stand once in each
/// version and are alike, the most that keep their order; and between
/// those, the pairing under which the most cells are the same.
fn pair(a: &[Line], b: &[Line], alike: &dyn Fn(&Line, &Line) -> usize) -> Vec<(usize, usize)> {
    let mut out: Vec<(usize, usize)> = Vec::new();
    let mut work = vec![(0, a.len(), 0, b.len())];
    while let Some((mut a0, mut a1, mut b0, mut b1)) = work.pop() {
        while a0 < a1 && b0 < b1 && a[a0].whole == b[b0].whole {
            out.push((a0, b0));
            a0 += 1;
            b0 += 1;
        }
        while a0 < a1 && b0 < b1 && a[a1 - 1].whole == b[b1 - 1].whole {
            a1 -= 1;
            b1 -= 1;
            out.push((a1, b1));
        }
        if a0 == a1 || b0 == b1 {
            continue;
        }
        let anchors = once_in_each(&a[a0..a1], &b[b0..b1]);
        if anchors.is_empty() {
            closest(a, b, (a0, a1, b0, b1), alike, &mut out);
            continue;
        }
        let (mut i, mut j) = (a0, b0);
        for (x, y) in anchors {
            let (x, y) = (a0 + x, b0 + y);
            out.push((x, y));
            work.push((i, x, j, y));
            i = x + 1;
            j = y + 1;
        }
        work.push((i, a1, j, b1));
    }
    out.sort_unstable();
    out
}

/// The lines found exactly once on each side and alike, the longest run of
/// them that ascends on both.
fn once_in_each(a: &[Line], b: &[Line]) -> Vec<(usize, usize)> {
    let mut seen: HashMap<u64, (usize, usize, usize, usize)> = HashMap::new();
    for (i, l) in a.iter().enumerate() {
        let e = seen.entry(l.whole).or_default();
        e.0 += 1;
        e.1 = i;
    }
    for (j, l) in b.iter().enumerate() {
        if let Some(e) = seen.get_mut(&l.whole) {
            e.2 += 1;
            e.3 = j;
        }
    }
    let mut both: Vec<(usize, usize)> = seen
        .values()
        .filter(|e| e.0 == 1 && e.2 == 1)
        .map(|e| (e.1, e.3))
        .collect();
    both.sort_unstable();
    // The longest ascending run of the second, by patience: the last of each
    // pile, and what stood on the pile before when each was laid.
    let mut piles: Vec<usize> = Vec::new();
    let mut before: Vec<Option<usize>> = Vec::with_capacity(both.len());
    for (k, &(_, j)) in both.iter().enumerate() {
        let at = piles.partition_point(|&p| both[p].1 < j);
        before.push(at.checked_sub(1).map(|q| piles[q]));
        if at == piles.len() {
            piles.push(k);
        } else {
            piles[at] = k;
        }
    }
    let mut out = Vec::with_capacity(piles.len());
    let mut at = piles.last().copied();
    while let Some(k) = at {
        out.push(both[k]);
        at = before[k];
    }
    out.reverse();
    out
}

/// A stretch with nothing found once on each side: the pairing, in order,
/// under which the most cells are the same, two lines a pair only where at
/// least half of what the fuller holds is the same. The first with the
/// first, the second with the second, where that does as well.
fn closest(
    a: &[Line],
    b: &[Line],
    (a0, a1, b0, b1): (usize, usize, usize, usize),
    alike: &dyn Fn(&Line, &Line) -> usize,
    out: &mut Vec<(usize, usize)>,
) {
    let (m, n) = (a1 - a0, b1 - b0);
    let widest = |l: &[Line]| l.iter().map(|x| x.cells.len()).max().unwrap_or(0);
    let widest = widest(&a[a0..a1]).max(widest(&b[b0..b1])).max(1);
    if m.saturating_mul(n).saturating_mul(widest) > PAIR_WORK {
        return;
    }
    let score = |i: usize, j: usize| {
        let (x, y) = (&a[a0 + i], &b[b0 + j]);
        let n = alike(x, y);
        if 2 * n >= x.cells.len().max(y.cells.len()) {
            n
        } else {
            0
        }
    };
    let scores: Vec<usize> = (0..m)
        .flat_map(|i| (0..n).map(move |j| (i, j)))
        .map(|(i, j)| score(i, j))
        .collect();
    let w = n + 1;
    let mut best = vec![0usize; (m + 1) * w];
    for i in (0..m).rev() {
        for j in (0..n).rev() {
            let paired = scores[i * n + j] + best[(i + 1) * w + j + 1];
            best[i * w + j] = paired.max(best[(i + 1) * w + j]).max(best[i * w + j + 1]);
        }
    }
    if m == n && (0..m).map(|i| scores[i * n + i]).sum::<usize>() >= best[0] {
        out.extend(
            (0..m)
                .filter(|i| scores[i * n + i] > 0)
                .map(|i| (a0 + i, b0 + i)),
        );
        return;
    }
    let (mut i, mut j) = (0, 0);
    while i < m && j < n {
        let s = scores[i * n + j];
        if s > 0 && best[i * w + j] == s + best[(i + 1) * w + j + 1] {
            out.push((a0 + i, b0 + j));
            i += 1;
            j += 1;
        } else if best[i * w + j] == best[(i + 1) * w + j] {
            i += 1;
        } else {
            j += 1;
        }
    }
}

/// A number standing for a line of one comparison, asked only whether two
/// are the same: Rust's own hasher, whose numbers a release of Rust may
/// change and whose order nothing here reads.
pub fn hash_of(value: &impl std::hash::Hash) -> u64 {
    use std::hash::{BuildHasher, BuildHasherDefault};
    BuildHasherDefault::<std::collections::hash_map::DefaultHasher>::default().hash_one(value)
}

/// A number standing for what a cell holds, given as 16-bit units, the same
/// in every build of this crate and in the add-in's VBA, which computes it
/// too (`AXM.11`; `VLA_Align.bas`'s `AlignIdOfText` and `AlignIdOfNumber`).
/// [`align_columns`] reads
/// its order, keeping a column's smallest, so the number is written out here
/// and not left to a hasher: two lanes of 32 bits, each taking a unit and
/// multiplying, and two closing rounds that fold a lane's high half into its
/// low. Each half of a multiplier is below 2^15, so that a 32-bit product is
/// three products that fit the signed 32 bits VBA has. Held by its vectors
/// below and, through the cases, by the VBA.
pub fn number_of(units: impl IntoIterator<Item = u16>) -> u64 {
    const MULTIPLIERS: [u32; 2] = [0x1656_67B1, 0x1B87_3593];
    let mut lanes: [u32; 2] = [0x811C_9DC5, 0x9E37_79B9];
    for unit in units {
        for (lane, by) in lanes.iter_mut().zip(MULTIPLIERS) {
            *lane = (*lane ^ u32::from(unit)).wrapping_mul(by);
        }
    }
    for (lane, by) in lanes.iter_mut().zip(MULTIPLIERS) {
        for _ in 0..2 {
            *lane = (*lane ^ (*lane >> 16)).wrapping_mul(by);
        }
    }
    (u64::from(lanes[0]) << 32) | u64::from(lanes[1])
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Cells of a sheet written as rows of words, `.` a blank.
    fn cells(rows: &[&str]) -> Vec<(u32, u32, u64)> {
        let mut out = Vec::new();
        for (r, row) in rows.iter().enumerate() {
            for (c, word) in row.split_whitespace().enumerate() {
                if word != "." {
                    out.push((r as u32 + 1, c as u32 + 1, hash_of(&word)));
                }
            }
        }
        out
    }

    fn moves(old: &[&str], new: &[&str]) -> (Vec<u32>, Vec<u32>, Vec<u32>, Vec<u32>) {
        let m = align(&cells(old), &cells(new));
        (
            m.rows.removed(),
            m.rows.added(),
            m.columns.removed(),
            m.columns.added(),
        )
    }

    const LEDGER: [&str; 6] = [
        "item qty cost",
        "bolt 4 f",
        "nut 9 f",
        "gear 2 f",
        "cam 7 f",
        "total . sum",
    ];

    #[test]
    fn an_inserted_row_is_found_where_it_stands() {
        let mut new = LEDGER.to_vec();
        new.insert(3, "belt 5 f");
        assert_eq!(moves(&LEDGER, &new), (vec![], vec![4], vec![], vec![]));
        assert_eq!(moves(&new, &LEDGER), (vec![4], vec![], vec![], vec![]));
        // At the top, above everything, and just above the total.
        let mut top = LEDGER.to_vec();
        top.insert(0, "Parts . .");
        assert_eq!(moves(&LEDGER, &top), (vec![], vec![1], vec![], vec![]));
        let mut last = LEDGER.to_vec();
        last.insert(5, "shaft 1 f");
        assert_eq!(moves(&LEDGER, &last), (vec![], vec![6], vec![], vec![]));
    }

    #[test]
    fn an_empty_row_inserted_is_found_too() {
        let mut new = LEDGER.to_vec();
        new.insert(3, ". . .");
        assert_eq!(moves(&LEDGER, &new), (vec![], vec![4], vec![], vec![]));
        // A row put in above an empty one: the empty one is the old one.
        let gap = ["a 1", ". .", "z 26"];
        let filled = ["a 1", "b 2", ". .", "z 26"];
        assert_eq!(moves(&gap, &filled), (vec![], vec![2], vec![], vec![]));
        let below = ["a 1", ". .", "b 2", "z 26"];
        assert_eq!(moves(&gap, &below), (vec![], vec![3], vec![], vec![]));
    }

    #[test]
    fn a_row_typed_under_the_last_moved_nothing() {
        let mut new = LEDGER[..5].to_vec();
        new.push("shaft 1 f");
        assert_eq!(moves(&LEDGER[..5], &new), (vec![], vec![], vec![], vec![]));
        assert!(align(&cells(&LEDGER[..5]), &cells(&new)).is_still());
    }

    #[test]
    fn a_changed_row_beside_an_inserted_one_is_still_itself() {
        // The gear's quantity changed, the belt came in above it, and the
        // total's formula reaches further.
        let new = [
            "item qty cost",
            "bolt 4 f",
            "nut 9 f",
            "belt 5 f",
            "gear 3 f",
            "cam 7 f",
            "total . sum",
        ];
        assert_eq!(moves(&LEDGER, &new), (vec![], vec![4], vec![], vec![]));
    }

    #[test]
    fn a_changed_sheet_where_nothing_moved_is_still() {
        let new = [
            "item qty cost",
            "bolt 5 f",
            "washer 1 g",
            "gear 2 f",
            "cam 8 f",
            "total . sum",
        ];
        assert!(align(&cells(&LEDGER), &cells(&new)).is_still());
        assert!(align(&cells(&LEDGER), &cells(&LEDGER)).is_still());
        assert!(align(&[], &cells(&LEDGER)).is_still());
        assert!(align(&cells(&LEDGER), &[]).is_still());
    }

    #[test]
    fn an_inserted_column_is_found_and_a_row_beside_it() {
        let new: Vec<String> = LEDGER
            .iter()
            .map(|r| {
                let w: Vec<&str> = r.split_whitespace().collect();
                format!("{} {} tax {}", w[0], w[1], w[2])
            })
            .collect();
        let new: Vec<&str> = new.iter().map(String::as_str).collect();
        assert_eq!(moves(&LEDGER, &new), (vec![], vec![], vec![], vec![3]));
        assert_eq!(moves(&new, &LEDGER), (vec![], vec![], vec![3], vec![]));
        let mut both = new.clone();
        both.insert(2, "pin 8 tax f");
        assert_eq!(moves(&LEDGER, &both), (vec![], vec![3], vec![], vec![3]));
    }

    #[test]
    fn an_axis_answers_both_ways() {
        // Old 1 to 3 stand, 4 and 5 were removed, one was added above old 8.
        let axis = Axis {
            runs: vec![
                Run {
                    from: 1,
                    to: 3,
                    new: 1,
                },
                Run {
                    from: 6,
                    to: 7,
                    new: 4,
                },
                Run {
                    from: 8,
                    to: 20,
                    new: 7,
                },
            ],
            max: 20,
        };
        assert_eq!(axis.new_of(3), Some(3));
        assert_eq!(axis.new_of(4), None);
        assert_eq!(axis.new_of(6), Some(4));
        assert_eq!(axis.new_of(8), Some(7));
        assert_eq!(axis.old_of(6), None);
        assert_eq!(axis.old_of(7), Some(8));
        assert_eq!(axis.old_of(1), Some(1));
        assert_eq!(axis.removed(), vec![4, 5]);
        assert_eq!(axis.added(), vec![6]);
        assert!(!axis.is_still());
        for new in 1..=19 {
            if let Some(old) = axis.old_of(new) {
                assert_eq!(axis.new_of(old), Some(new));
            }
        }
        // A range whose end went shrinks to what stands; one wholly gone is
        // no range.
        assert_eq!(axis.span(1, 5), Some((1, 3)));
        assert_eq!(axis.span(4, 9), Some((4, 8)));
        assert_eq!(axis.span(4, 5), None);
    }

    fn inserted(rows: &[u32], columns: &[u32]) -> Moves {
        // One place added at each number given, as it stands afterwards.
        let axis = |added: &[u32], max: u32| {
            let mut runs = Vec::new();
            let (mut from, mut new) = (1, 1);
            for &at in added {
                let to = from + (at - new) - 1;
                if to >= from {
                    runs.push(Run { from, to, new });
                }
                from = to + 1;
                new = at + 1;
            }
            runs.push(Run { from, to: max, new });
            Axis { runs, max }
        };
        Moves {
            rows: axis(rows, MAX_ROW),
            columns: axis(columns, MAX_COLUMN),
        }
    }

    #[test]
    fn a_formula_moves_as_excel_moves_it() {
        let m = inserted(&[11], &[]);
        let f = |text: &str| {
            moved_formula(text, |s| (s.is_empty() || s == "Ledger").then_some(&m))
                .unwrap_or_else(|| text.to_string())
        };
        // Below it: down by one. Above it: as it was. Across it: longer.
        assert_eq!(f("=B11*C11"), "=B12*C12");
        assert_eq!(f("=B10*C10"), "=B10*C10");
        assert_eq!(f("=SUM(C2:C201)"), "=SUM(C2:C202)");
        // A range that ends just above it does not take it in.
        assert_eq!(f("=SUM(C2:C10)"), "=SUM(C2:C10)");
        // The marks stay, a whole column is a whole column, a spill moves.
        assert_eq!(f("=$B$11+B$11+SUM(C:C)"), "=$B$12+B$12+SUM(C:C)");
        assert_eq!(f("=SUM(11:12)"), "=SUM(12:13)");
        assert_eq!(f("=SUM(D11#)"), "=SUM(D12#)");
        // Its own name, another sheet's, another workbook's, a text's, a
        // name's and a Table's.
        assert_eq!(f("=Ledger!B11"), "=Ledger!B12");
        assert_eq!(f("=Other!B11+Ledger!B20"), "=Other!B11+Ledger!B21");
        assert_eq!(f("=[1]Ledger!B11&\"B11\""), "=[1]Ledger!B11&\"B11\"");
        assert_eq!(f("=Rate*Sales[Amount]"), "=Rate*Sales[Amount]");
        // A range written backwards stays so.
        assert_eq!(f("=SUM(C201:C2)"), "=SUM(C202:C2)");
    }

    #[test]
    fn a_formula_whose_row_went_says_so_as_excel_does() {
        let gone = Moves {
            rows: Axis {
                runs: vec![
                    Run {
                        from: 1,
                        to: 4,
                        new: 1,
                    },
                    Run {
                        from: 6,
                        to: MAX_ROW,
                        new: 5,
                    },
                ],
                max: MAX_ROW,
            },
            columns: Axis::still(MAX_COLUMN),
        };
        let f = |text: &str| moved_formula(text, |_| Some(&gone)).unwrap();
        assert_eq!(f("=A5*2"), "=#REF!*2");
        assert_eq!(f("=Model!A5*2"), "=Model!#REF!*2");
        assert_eq!(f("=SUM(A2:A5)"), "=SUM(A2:A4)");
        assert_eq!(f("=SUM(A5:A5)"), "=SUM(#REF!)");
        assert_eq!(f("=SUM(A:A)"), "=SUM(A:A)");
        assert_eq!(f("=A6"), "=A5");
    }

    #[test]
    fn a_formula_that_names_no_moved_sheet_is_not_written_again() {
        let m = inserted(&[2], &[]);
        assert_eq!(
            moved_formula("=Other!A5+Rate", |s| (s == "Ledger").then_some(&m)),
            None
        );
        assert_eq!(moved_formula("=1+2", |_| Some(&m)), None);
    }

    #[test]
    fn a_skeleton_is_what_an_insertion_leaves() {
        assert_eq!(skeleton("=B11*C11"), skeleton("=B12*C12"));
        assert_ne!(skeleton("=B11*C11"), skeleton("=B11+C11"));
        assert_ne!(skeleton("=A1&\"B11\""), skeleton("=A1&\"B12\""));
        assert_eq!(skeleton("=SUM(C2:C201)"), skeleton("=SUM(C2:C202)"));
    }

    #[test]
    fn a_cell_s_number_is_written_out_and_is_the_same_everywhere() {
        // The vectors are a third writing's (Python's), which the add-in's
        // VBA is pinned to as well (`VLA_Tests_Diff.bas`).
        let text = |kind: u16, s: &str| number_of(std::iter::once(kind).chain(s.encode_utf16()));
        assert_eq!(number_of([]), 0xC298_AE78_41D8_D292);
        assert_eq!(number_of([0]), 0x8F83_07CF_AD6A_135A);
        assert_eq!(text(0, "=SUM(\u{0})"), 0x1AEB_AE73_70E4_9B8F);
        assert_eq!(text(3, "\"freight\""), 0x8847_23B3_E581_90C9);
        assert_eq!(text(3, "true"), 0xEB2F_BED7_8411_BDE5);
        assert_eq!(text(3, "\"caf\u{e9} \u{1F600}\""), 0x3D89_59C9_9EFE_AB97);
    }
}
