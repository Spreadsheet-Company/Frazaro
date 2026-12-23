//! What the two runners of the recalculation floors share (`KERNEL.49`, its
//! first slice): the processor's clock, a computation that never changes timed
//! beside every timed step, the hand-written Life it times, the statistics their
//! rows print, and the rows of a built file as the machine loads them. Moved
//! from `recalc.rs` whole, its items made visible to the runner that includes
//! them: `recalc.rs` and `memory.rs` each name this file by its path, an
//! example's module and no example of its own (Cargo makes an example of a
//! file under `examples/` or of a folder's `main.rs`, and of nothing else).
//! Each runner uses part of it, so the part one leaves is no warning.
#![allow(dead_code)]

use std::hint::black_box;
use std::time::Instant;

/// The most the hand-written Life's time may move across a fixture, in percent.
pub(crate) const CLOCK_SPREAD_MAX: f64 = 10.0;
pub(crate) const PROBE_GENERATIONS: usize = 20;
pub(crate) const PROBE_BATCHES: usize = 3;
pub(crate) const START_READINGS: usize = 5;

/// The plane of the Life fixture, `A1:LH200`.
pub(crate) const W: usize = 320;
pub(crate) const H: usize = 200;

// ---- the reference: Life by hand -----------------------------------------

/// The soup of the rule's first frame, its own arithmetic: two linear forms
/// of the seed, the row and the column modulo a prime, their product `h`, and
/// a cell alive when `h * h` modulo the prime is under three eighths of it.
pub(crate) fn soup(seed: u64) -> Vec<u8> {
    let p: u64 = 67_108_859;
    let t: u64 = 25_165_822;
    let mut g = vec![0u8; W * H];
    for r in 2..H as u64 {
        for c in 2..W as u64 {
            let a = (seed * 1_103_515 + r * 1_597_334 + c * 1_830_421 + 12_345) % p;
            let b = (seed * 2_012_345 + r * 1_209_487 + c * 1_949_213 + 54_321) % p;
            let h = (a * b) % p;
            g[(r as usize - 1) * W + (c as usize - 1)] = u8::from((h * h) % p < t);
        }
    }
    g
}

/// One generation of Conway's rule over the plane into `n`, the border dead.
pub(crate) fn generation_into(g: &[u8], n: &mut [u8]) {
    for r in 1..H - 1 {
        for c in 1..W - 1 {
            let i = r * W + c;
            let others = g[i - W - 1]
                + g[i - W]
                + g[i - W + 1]
                + g[i - 1]
                + g[i + 1]
                + g[i + W - 1]
                + g[i + W]
                + g[i + W + 1];
            n[i] = u8::from(others == 3 || (g[i] == 1 && others == 2));
        }
    }
}

pub(crate) fn generation(g: &[u8]) -> Vec<u8> {
    let mut n = vec![0u8; W * H];
    generation_into(g, &mut n);
    n
}

/// The hand-written Life over a fixed workload, timed: milliseconds a
/// generation, the best of a few batches, allocating nothing.
pub(crate) struct Probe {
    fixed: Vec<u8>,
    a: Vec<u8>,
    b: Vec<u8>,
}

impl Probe {
    pub(crate) fn new(fixed: Vec<u8>) -> Probe {
        let a = fixed.clone();
        let b = vec![0u8; fixed.len()];
        Probe { fixed, a, b }
    }

    pub(crate) fn read(&mut self) -> f64 {
        let mut best = f64::INFINITY;
        for _ in 0..PROBE_BATCHES {
            self.a.copy_from_slice(&self.fixed);
            generation_into(&self.a, &mut self.b);
            let t = Instant::now();
            for _ in 0..PROBE_GENERATIONS / 2 {
                generation_into(black_box(&self.a), &mut self.b);
                generation_into(black_box(&self.b), &mut self.a);
            }
            black_box(&self.a);
            best = best.min(t.elapsed().as_secs_f64() * 1e3);
        }
        best / PROBE_GENERATIONS as f64
    }
}

pub(crate) fn median(v: &[f64]) -> f64 {
    let mut s = v.to_vec();
    s.sort_by(f64::total_cmp);
    let n = s.len();
    if n == 0 {
        0.0
    } else if n % 2 == 1 {
        s[n / 2]
    } else {
        (s[n / 2 - 1] + s[n / 2]) / 2.0
    }
}

pub(crate) fn range(v: &[f64]) -> (f64, f64) {
    let lo = v.iter().copied().fold(f64::INFINITY, f64::min);
    let hi = v.iter().copied().fold(0.0, f64::max);
    (lo, hi)
}

/// How far the clock moved: its readings' 10th to 90th percentile over
/// their median, in percent, so that one interrupted reading is not a moved
/// clock and a throttled tenth of the run is.
pub(crate) fn spread(clocks: &[f64]) -> f64 {
    let m = median(clocks);
    if m <= 0.0 || clocks.is_empty() {
        return 0.0;
    }
    let mut c = clocks.to_vec();
    c.sort_by(f64::total_cmp);
    let at = |q: f64| c[((c.len() - 1) as f64 * q).round() as usize];
    (at(0.9) - at(0.1)) / m * 100.0
}

pub(crate) fn drift(now: f64, start: f64) -> f64 {
    if start <= 0.0 {
        0.0
    } else {
        (now / start - 1.0) * 100.0
    }
}

pub(crate) fn thousands(n: u64) -> String {
    let s = n.to_string();
    let mut out = String::new();
    for (i, ch) in s.chars().enumerate() {
        if i > 0 && (s.len() - i) % 3 == 0 {
            out.push(',');
        }
        out.push(ch);
    }
    out
}

// ---- a program built -------------------------------------------------------

/// A bench program's defined names, its `# bench: name <name> <text>`
/// comments, each text as a workbook holds a name's, with no `=` and no space:
/// the names no sentence writes (`KERNEL.29`, the adder's named functions).
pub(crate) fn names_of(program: &str) -> Vec<(String, String)> {
    program
        .lines()
        .filter_map(|line| {
            let rest = line.trim().strip_prefix("# bench:")?;
            match rest.split_whitespace().collect::<Vec<_>>().as_slice() {
                ["name", name, text] => Some((name.to_string(), text.to_string())),
                _ => None,
            }
        })
        .collect()
}

/// A bench program built as `frazaro build` builds it, through the core's own
/// surface (`api::english_build_xlsx`); one that defines names translated and
/// built by the same steps, its names added to the workbook before `Calc`
/// folds each formula's value into it (`KERNEL.29`). The build's refusal is
/// the text, by its line.
pub(crate) fn build_program(
    program: &str,
    prelude: &str,
    english: &str,
) -> Result<Vec<u8>, String> {
    use frazaro_core::{api, build, excel, sheet::ooxml};
    let refused = |line: u32, text: &str| format!("the build refused at line {line}: {text}");
    let names = names_of(program);
    if names.is_empty() {
        return api::english_build_xlsx(program, prelude, &[english])
            .map_err(|e| refused(e.line, &e.refusal.text));
    }
    let vla = api::english_translate_text_to_vla(program, prelude, &[english])
        .map_err(|e| refused(e.line, &e.refusal.text))?;
    let mut wb = build::build_workbook(program, &vla, prelude, &[english])
        .map_err(|r| refused(0, &r.text))?;
    wb.defined_names.extend(names);
    let library = excel::library();
    let values = vla_lang::calc::Calc::run(&wb, &library);
    ooxml::workbook_bytes_valued(&wb, &values)
        .ok_or_else(|| refused(0, "the workbook is too large to write"))
}

// ---- the file read back into the machine ----------------------------------

/// The reader's rows of the built file as the machine loads them: a cell's
/// cached value, which the reader prints as a `cell` row before the cell's
/// `formula` row and the machine would read as a second write of the cell,
/// left out, the machine computing its own and being held to it; the rows of
/// the sheet Excel keeps the previous frame in, which is the machine's own
/// twin; and a formula's word, which every record says since `KERNEL.55`'s
/// third slice, so that each program computes as the legacy kind its floors
/// were measured by, the lookups' 20,000 the writer holds dynamic among them,
/// and a program written dynamic is its own ([`written_dynamic`]).
pub(crate) fn rows_for_machine(rows: &str, twin: Option<&str>) -> String {
    let lines: Vec<&str> = rows.lines().collect();
    let key = |s: &str, head: &str| -> Option<String> {
        let rest = s.strip_prefix(head)?;
        let mut words = rest.splitn(3, ' ');
        Some(format!("{} {}", words.next()?, words.next()?))
    };
    let twin_word = twin.map(|t| format!("\"{t}\""));
    let mut out = String::with_capacity(rows.len());
    for (i, line) in lines.iter().enumerate() {
        if twin_word.is_some() && line.split(' ').nth(1) == twin_word.as_deref() {
            continue;
        }
        if line.starts_with("(cell ") {
            if let (Some(a), Some(b)) = (
                key(line, "(cell "),
                lines.get(i + 1).and_then(|n| key(n, "(formula ")),
            ) {
                if a == b {
                    continue;
                }
            }
        }
        let unworded = match line.starts_with("(formula ") {
            true => line
                .strip_suffix(" dynamic)")
                .or_else(|| line.strip_suffix(" array)")),
            false => None,
        };
        match unworded {
            Some(head) => {
                out.push_str(head);
                out.push(')');
            }
            None => out.push_str(line),
        }
        out.push('\n');
    }
    out
}

/// A fixture's rows written dynamic (`KERNEL.55`, its decision 8): every
/// `formula` row, each its own cell's as the reader prints a file's formulas
/// and [`rows_for_machine`] leaves them, its word dropped, given the word
/// `dynamic`, as Excel 365's file holds a formula typed where it could spill;
/// every other row as it stands.
pub(crate) fn written_dynamic(rows: &str) -> String {
    let mut out = String::with_capacity(rows.len() + rows.len() / 4);
    for line in rows.lines() {
        match line.strip_suffix(')') {
            Some(head) if line.starts_with("(formula ") => {
                out.push_str(head);
                out.push_str(" dynamic)");
            }
            _ => out.push_str(line),
        }
        out.push('\n');
    }
    out
}

/// A fixture written through a defined name beside its twin written by the
/// address (`KERNEL.78`): the name, the sheet whose formulas read it, and the
/// cell it names there, every `$` held, as the twin's formulas write it.
pub(crate) struct Named {
    pub(crate) fixture: &'static str,
    pub(crate) twin: &'static str,
    pub(crate) name: &'static str,
    pub(crate) sheet: &'static str,
    pub(crate) address: &'static str,
}

/// The fixtures written through a defined name, which both runners derive: the
/// column's, its 20,000 formulas of column B reading `Rate` where the
/// column's read `$E$1`, the cell its edit writes.
pub(crate) const NAMED: [Named; 1] = [Named {
    fixture: "column-named",
    twin: "column",
    name: "Rate",
    sheet: "Output",
    address: "$E$1",
}];

/// A fixture's rows written through a defined name (`KERNEL.78`): a `name`
/// row for the name, its text the address on its sheet, and every `formula`
/// row of that sheet reading the name wherever it wrote the address; every
/// other row as it stands. The rows, and the formulas that read the name: none
/// is a fixture that is its twin, which its runner refuses.
pub(crate) fn written_named(rows: &str, named: &Named) -> (String, usize) {
    let mut out = String::with_capacity(rows.len() + 64);
    out.push_str(&format!(
        "(name \"{}\" \"{}!{}\")\n",
        named.name, named.sheet, named.address
    ));
    let of_sheet = format!("(formula \"{}\" ", named.sheet);
    let mut readers = 0;
    for line in rows.lines() {
        match line.starts_with(&of_sheet) {
            true => {
                let (text, read) = address_named(line, named);
                readers += usize::from(read > 0);
                out.push_str(&text);
            }
            false => out.push_str(line),
        }
        out.push('\n');
    }
    (out, readers)
}

/// A formula row with the name wherever it wrote the address as a reference of
/// its own: not inside a longer one (`$E$10`, `$AE$1`), and not after a
/// sheet's name, where a name would be read as that sheet's. The row, and the
/// places written.
fn address_named(line: &str, named: &Named) -> (String, usize) {
    let mut out = String::with_capacity(line.len());
    let mut written = 0;
    let mut rest = line;
    while let Some(k) = rest.find(named.address) {
        let after = &rest[k + named.address.len()..];
        let before = out.chars().chain(rest[..k].chars()).next_back();
        let inside = after.starts_with(|c: char| c.is_ascii_alphanumeric())
            || before.is_some_and(|c| c.is_ascii_alphanumeric() || c == '!' || c == '$');
        out.push_str(&rest[..k]);
        match inside {
            true => out.push_str(named.address),
            false => {
                out.push_str(named.name);
                written += 1;
            }
        }
        rest = after;
    }
    out.push_str(rest);
    (out, written)
}
