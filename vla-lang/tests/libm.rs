//! `SIN` and `^` in an engine's machine, through the public API an outside user
//! has (KERNEL.77): each the language's own, the same bits on every target, so
//! that the values below are held as the record spells them, digit for digit,
//! wherever the tests run; and no line of the crate asks a platform's library
//! for a function the platform rounds its own way.

use std::path::{Path, PathBuf};

use vla_lang::calc::library;
use vla_lang::machine::{Machine, Viewed};

const GRID: &str = "(sheet \"S\" visible)\n\
(cell \"S\" \"A1\" 1)\n\
(cell \"S\" \"A2\" 36499)\n\
(cell \"S\" \"A3\" 0.5)\n\
(formula \"S\" \"B1\" \"=SIN(A1)\")\n\
(formula \"S\" \"B2\" \"=1.0004^A2\")\n\
(formula \"S\" \"B3\" \"=SIN(6.283185307179586*A2/1461)\")\n\
(formula \"S\" \"B4\" \"=2^A3\")\n\
(formula \"S\" \"B5\" \"=10^-5\")\n\
(formula \"S\" \"B6\" \"=SIN(1E+22)\")\n\
(formula \"S\" \"B7\" \"=2^-1074\")\n\
(formula \"S\" \"B8\" \"=0.9999998293487014^-4142879069.0211945\")\n\
(formula \"S\" \"B9\" \"=0^0\")\n\
(formula \"S\" \"B10\" \"=0^-1\")\n\
(formula \"S\" \"B11\" \"=(-8)^(1/3)\")\n\
(formula \"S\" \"B12\" \"=(-2)^3\")\n\
(formula \"S\" \"B13\" \"=(-8)^(1/2)\")\n\
(formula \"S\" \"C1:C4\" \"=SIN(ROW()*100000)\")\n\
(formula \"S\" \"D1:D4\" \"=1.5^(ROW()/3)\")\n";

/// The value the machine's record shows for a cell of `S`.
fn value(m: &Machine, addr: &str) -> String {
    let record = match m.view("values", "S", None) {
        Ok(Viewed::Text(t)) => t,
        other => panic!("{other:?}"),
    };
    let head = format!("(value \"S\" \"{addr}\" ");
    record
        .lines()
        .find_map(|l| l.strip_prefix(&head)?.strip_suffix(')'))
        .unwrap_or_else(|| panic!("no value for {addr} in\n{record}"))
        .to_string()
}

#[test]
fn a_cell_s_sine_and_power_are_the_same_digits_on_every_target() {
    let mut m = Machine::load(GRID, library::language())
        .unwrap_or_else(|e| panic!("line {}: {}", e.line, e.refusal.text));
    assert!(m.step(0).done);
    // A number as the record spells it, the shortest digits that read back
    // as the same double.
    let number = |n: f64| format!("{n}");
    let error = |e: &str| format!("(error \"{e}\")");
    let held = [
        ("B1", number(0.8414709848078965)),
        // The measurement's last day: its fourth drift raised to it, and its
        // first wave's angle.
        ("B2", number(2184026.7379218615)),
        ("B3", number(-0.11158289958602481)),
        // A half is the square root, IEEE 754's own.
        ("B4", number(core::f64::consts::SQRT_2)),
        // A hundred-thousandth's own double, which the port missed by one.
        ("B5", number(0.00001)),
        // Past 2^53, where the reduction alone decides.
        ("B6", number(-0.8522008497671888)),
        // The least number a cell holds, exactly.
        ("B7", number(f64::from_bits(1))),
        // The port's far corner, a base beside 1 to an exponent past 2^31,
        // where it was right to thirteen digits and 670 doubles over this
        // one: the nearest double.
        ("B8", number(1.0987026160827717e307)),
        // The errors that stay the errors they are.
        ("B9", error("#NUM!")),
        ("B10", error("#DIV/0!")),
        // A negative number's odd root, as Excel takes it.
        ("B11", number(-2.0)),
        ("B12", number(-8.0)),
        // And no even root.
        ("B13", error("#NUM!")),
        // A fill of each, a cell at its own row.
        ("C1", number(0.03574879797201651)),
        ("C2", number(-0.0714518952125199)),
        ("C3", number(0.10706364941313236)),
        ("C4", number(-0.1425385350370594)),
        ("D1", number(1.1447142425533319)),
        ("D2", number(1.3103706971044482)),
        ("D3", number(1.5)),
        ("D4", number(1.7170713638299977)),
    ];
    let shown: Vec<(&str, String)> = held.iter().map(|(a, _)| (*a, value(&m, a))).collect();
    for ((addr, wanted), (_, got)) in held.iter().zip(&shown) {
        assert_eq!(got, wanted, "{addr}, where the record shows\n{shown:#?}");
    }
}

/// The functions a platform's library rounds its own way, as a line would ask
/// for one of a number: the standard library's, each the C library's natively
/// and the compiler's own in a browser's module.
const ASKED: [&str; 26] = [
    "sin", "cos", "tan", "asin", "acos", "atan", "atan2", "sinh", "cosh", "tanh", "asinh", "acosh",
    "atanh", "exp", "exp2", "exp_m1", "ln", "ln_1p", "log", "log2", "log10", "powf", "powi",
    "cbrt", "hypot", "sin_cos",
];

/// Every Rust file under a folder.
fn sources(folder: &Path, found: &mut Vec<PathBuf>) {
    let entries = std::fs::read_dir(folder).unwrap_or_else(|e| panic!("{}: {e}", folder.display()));
    for entry in entries {
        let path = entry.unwrap().path();
        if path.is_dir() {
            sources(&path, found);
        } else if path.extension().is_some_and(|e| e == "rs") {
            found.push(path);
        }
    }
}

#[test]
fn no_line_of_the_crate_asks_a_platform_for_a_function_it_rounds_its_own_way() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR"));
    let mut files = Vec::new();
    sources(&root.join("src"), &mut files);
    sources(&root.join("tests"), &mut files);
    assert!(
        files.len() > 60,
        "{} files found under src and tests, where the crate has more",
        files.len()
    );
    let mut asked = Vec::new();
    for file in &files {
        let text = std::fs::read_to_string(file).unwrap();
        for (number, line) in text.lines().enumerate() {
            let code = line.trim_start();
            if code.starts_with("//") {
                continue;
            }
            for name in ASKED {
                let of_a_value = format!(".{name}(");
                let by_its_path = format!("f64::{name}(");
                if code.contains(&of_a_value) || code.contains(&by_its_path) {
                    asked.push(format!("{}:{}: {code}", file.display(), number + 1));
                }
            }
        }
    }
    assert!(
        asked.is_empty(),
        "a function the platform rounds its own way is asked for, tests included, where the \
         language computes its own on every target (calc/sine.rs, calc/power.rs and \
         calc/exponential.rs, KERNEL.77): a function the library gains is written into the \
         language as those are, and a whole power is written out exactly\n{}",
        asked.join("\n")
    );
}
