//! `EXP`, `LN`, `LOG10`, `LOG`, `SQRT`, `PI` and `POWER` in an engine's machine,
//! through the public API an outside user has (KERNEL.77): the load refuses
//! none of them, each answers the double nearest its true value, so that the
//! values below are held as the record spells them, digit for digit, wherever
//! the tests run; an answer follows a write, a fill computes each at its own
//! place, a decay over a twin keeps its state from frame to frame, and a number
//! out of a function's reach is a value and the frame goes on.

use vla_lang::calc::{library, math};
use vla_lang::machine::{Machine, Viewed};

const GRID: &str = "(sheet \"S\" visible)\n\
(cell \"S\" \"A1\" 2)\n\
(cell \"S\" \"A2\" 10)\n\
(cell \"S\" \"A3\" 0.5)\n\
(formula \"S\" \"B1\" \"=EXP(A1)\")\n\
(formula \"S\" \"B2\" \"=LN(A1)\")\n\
(formula \"S\" \"B3\" \"=LOG10(A1)\")\n\
(formula \"S\" \"B4\" \"=LOG(A1,A2)\")\n\
(formula \"S\" \"B5\" \"=SQRT(A1)\")\n\
(formula \"S\" \"B6\" \"=PI()*A1\")\n\
(formula \"S\" \"B7\" \"=POWER(A1,A2)\")\n\
(formula \"S\" \"B8\" \"=LOG(A2)\")\n\
(formula \"S\" \"B9\" \"=EXP(-745)\")\n\
(formula \"S\" \"B10\" \"=EXP(2^-53)\")\n\
(formula \"S\" \"B11\" \"=LOG(243,3)\")\n\
(formula \"S\" \"B12\" \"=LOG(1-2^-52,1+2^-50)\")\n\
(formula \"S\" \"B13\" \"=LN(A3)\")\n\
(formula \"S\" \"B14\" \"=EXP(709.782712893384)\")\n\
(formula \"S\" \"B15\" \"=LOG10(1E+22)\")\n\
(formula \"S\" \"B16\" \"=PI()\")\n\
(formula \"S\" \"B17\" \"=LOG(1,A3)\")\n\
(formula \"S\" \"C1\" \"=S.last!C1*EXP(-A3)+1\")\n\
(formula \"S\" \"D1:L2\" \"=SQRT(COLUMN()-3)*ROW()\")\n\
(formula \"S\" \"E5:E8\" \"=LN(ROW())\")\n\
(formula \"S\" \"F5\" \"=LN(A4)\")\n\
(formula \"S\" \"F6\" \"=SQRT(-A1)\")\n\
(formula \"S\" \"F7\" \"=LOG(A1,1)\")\n\
(formula \"S\" \"F8\" \"=EXP(710)\")\n\
(formula \"S\" \"F9\" \"=LOG(A1,-A2)\")\n\
(formula \"S\" \"F10\" \"=POWER(0,0)\")\n\
(formula \"S\" \"F11\" \"=LOG10(-A1)\")\n\
(formula \"S\" \"F12\" \"=POWER(0,-A1)\")\n\
(formula \"S\" \"F13\" \"=POWER(-A1,1/3)\")\n\
(formula \"S\" \"F14\" \"=(-A2)^0.2\")\n\
(formula \"S\" \"F15\" \"=POWER(-A1,A3)\")\n";

fn stepped(m: &mut Machine) {
    assert!(m.step(0).done);
}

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

/// A number as the record spells it, the shortest digits that read back as
/// the same double.
fn number(n: f64) -> String {
    format!("{n}")
}

fn error(e: &str) -> String {
    format!("(error \"{e}\")")
}

fn loaded(grid: &str) -> Machine {
    let mut m = Machine::load(grid, library::language())
        .unwrap_or_else(|e| panic!("line {}: {}", e.line, e.refusal.text));
    stepped(&mut m);
    m
}

#[test]
fn each_elementary_function_is_the_same_digits_on_every_target() {
    let m = loaded(GRID);
    // Each the double nearest its true value, as decimal arithmetic of many
    // digits reads it (`tools/power_oracle.py`).
    let held = [
        ("B1", number(7.38905609893065)),
        ("B2", number(core::f64::consts::LN_2)),
        ("B3", number(core::f64::consts::LOG10_2)),
        // To the base 10 it is the logarithm to the base 10.
        ("B4", number(core::f64::consts::LOG10_2)),
        // The square root is IEEE 754's own.
        ("B5", number(core::f64::consts::SQRT_2)),
        ("B6", number(core::f64::consts::TAU)),
        ("B7", number(1024.0)),
        // A base left out is 10.
        ("B8", number(1.0)),
        // The least number a cell holds: e to -745 is 0.85 of it, nearer it
        // than nothing.
        ("B9", number(f64::from_bits(1))),
        // Past the tie between 1 and the double over it by half the
        // number's square, a hundred and seven binary places down.
        ("B10", number(1.0000000000000002)),
        // A rational logarithm, found in whole numbers: 243 is 3 to the fifth.
        ("B11", number(5.0)),
        // A hundred and fifty-four binary places past a tie, which the
        // patient way settles.
        ("B12", number(-0.25000000000000017)),
        ("B13", number(-core::f64::consts::LN_2)),
        // The last number of fifteen digits e can be raised to.
        ("B14", number(1.7976931348622732e308)),
        // A power of ten a double holds, exactly.
        ("B15", number(22.0)),
        ("B16", number(core::f64::consts::PI)),
        // The logarithm of 1 is nothing to a base under 1 too, with no sign.
        ("B17", number(0.0)),
        // The first frame's twin holds nothing.
        ("C1", number(1.0)),
        // The numbers that have no answer, each the error Excel documents.
        ("F5", error("#NUM!")),
        ("F6", error("#NUM!")),
        ("F7", error("#DIV/0!")),
        ("F8", error("#NUM!")),
        ("F9", error("#NUM!")),
        ("F10", error("#NUM!")),
        ("F11", error("#NUM!")),
        ("F12", error("#DIV/0!")),
        // A negative number's odd root, the third of -2 and the fifth of
        // -10, and no even root of it.
        ("F13", number(-1.2599210498948732)),
        ("F14", number(-1.5848931924611136)),
        ("F15", error("#NUM!")),
    ];
    for (addr, want) in held {
        assert_eq!(value(&m, addr), want, "{addr}");
    }
    // A fill computes each at its own place: the square roots of 1 to 9, and
    // twice each in the row under.
    let roots = [
        1.0,
        core::f64::consts::SQRT_2,
        1.7320508075688772,
        2.0,
        2.23606797749979,
        2.449489742783178,
        2.6457513110645907,
        2.8284271247461903,
        3.0,
    ];
    let columns = ["D", "E", "F", "G", "H", "I", "J", "K", "L"];
    for (column, root) in columns.iter().zip(roots) {
        assert_eq!(value(&m, &format!("{column}1")), number(root), "{column}1");
        assert_eq!(
            value(&m, &format!("{column}2")),
            number(root * 2.0),
            "{column}2"
        );
    }
    let logarithms = [
        1.6094379124341003,
        1.791759469228055,
        1.9459101490553132,
        2.0794415416798357,
    ];
    for (row, logarithm) in (5..=8).zip(logarithms) {
        assert_eq!(value(&m, &format!("E{row}")), number(logarithm), "E{row}");
    }
}

#[test]
fn an_answer_follows_each_write() {
    let mut m = loaded(GRID);
    m.write("(cell \"S\" \"A1\" 8)").unwrap();
    stepped(&mut m);
    let eight = [
        ("B1", 2980.9579870417283),
        ("B2", 2.0794415416798357),
        ("B3", 0.9030899869919435),
        ("B4", 0.9030899869919435),
        ("B5", 2.8284271247461903),
        ("B6", 25.132741228718345),
        ("B7", 1073741824.0),
        ("B8", 1.0),
    ];
    for (addr, want) in eight {
        assert_eq!(value(&m, addr), number(want), "{addr}");
    }
    assert_eq!(value(&m, "F6"), error("#NUM!"));

    // The base written, the readers of the base compute again: 8 is 2 to the
    // third, exactly.
    m.write("(cell \"S\" \"A2\" 2)").unwrap();
    stepped(&mut m);
    assert_eq!(value(&m, "B4"), number(3.0));
    assert_eq!(value(&m, "B7"), number(64.0));
    assert_eq!(value(&m, "B8"), number(core::f64::consts::LOG10_2));
    assert_eq!(value(&m, "B1"), number(2980.9579870417283));
}

#[test]
fn a_decay_over_its_twin_keeps_its_state_from_frame_to_frame() {
    // Each frame the last frame's value times e to less a half, and 1: the
    // product IEEE 754's own, of the double nearest e to less a half.
    let mut m = loaded(GRID);
    let decay = 0.6065306597126334;
    let mut held = 1.0;
    for frame in 1..=4 {
        assert_eq!(value(&m, "C1"), number(held), "frame {frame}");
        stepped(&mut m);
        held = held * decay + 1.0;
    }
    assert_eq!(value(&m, "C1"), number(2.3328755442691183));

    // No decay from the frame it is written at: e to nothing is 1.
    m.write("(cell \"S\" \"A3\" 0)").unwrap();
    stepped(&mut m);
    assert_eq!(value(&m, "C1"), number(held + 1.0));
}

#[test]
fn a_number_out_of_a_function_s_reach_is_a_value_and_the_frame_goes_on() {
    let mut m = loaded(GRID);
    let num = error("#NUM!");
    for bad in ["0", "-1", "-0.5"] {
        m.write(&format!("(cell \"S\" \"A1\" {bad})")).unwrap();
        stepped(&mut m);
        // A logarithm has no answer, to any base; a root has one for 0.
        assert_eq!(value(&m, "B2"), num, "{bad}");
        assert_eq!(value(&m, "B3"), num, "{bad}");
        assert_eq!(value(&m, "B4"), num, "{bad}");
        assert_eq!(value(&m, "B5") == num, bad != "0", "{bad}");
    }
    // e to a number has one all the same, and the rest of the frame is computed.
    assert_eq!(value(&m, "B1"), number(0.6065306597126334));
    assert_eq!(value(&m, "B6"), number(-core::f64::consts::FRAC_PI_2));
    assert_eq!(value(&m, "B8"), number(1.0));

    m.write("(cell \"S\" \"A1\" \"x\")").unwrap();
    stepped(&mut m);
    for addr in ["B1", "B2", "B3", "B4", "B5", "B6", "B7"] {
        assert_eq!(value(&m, addr), error("#VALUE!"), "{addr}");
    }

    // A base of 1 divides by nothing; a base under nothing has no logarithm.
    m.write("(cell \"S\" \"A1\" 2)").unwrap();
    m.write("(cell \"S\" \"A2\" 1)").unwrap();
    stepped(&mut m);
    assert_eq!(value(&m, "B4"), error("#DIV/0!"));
    assert_eq!(value(&m, "B7"), number(2.0));
    m.write("(cell \"S\" \"A2\" -3)").unwrap();
    stepped(&mut m);
    assert_eq!(value(&m, "B4"), num);
    assert_eq!(value(&m, "B8"), num);
    assert_eq!(value(&m, "B7"), number(0.125));

    // Past the doubles' end the answer is an error, and under their least 0.
    m.write("(cell \"S\" \"A1\" 710)").unwrap();
    stepped(&mut m);
    assert_eq!(value(&m, "B1"), num);
    m.write("(cell \"S\" \"A1\" -746)").unwrap();
    stepped(&mut m);
    assert_eq!(value(&m, "B1"), number(0.0));

    // Back in reach, every reader computes again.
    m.write("(cell \"S\" \"A1\" 2)").unwrap();
    m.write("(cell \"S\" \"A2\" 10)").unwrap();
    stepped(&mut m);
    assert_eq!(value(&m, "B1"), number(7.38905609893065));
    assert_eq!(value(&m, "B4"), number(core::f64::consts::LOG10_2));
    assert_eq!(value(&m, "B7"), number(1024.0));
}

#[test]
fn a_machine_refuses_none_of_the_seven_and_a_run_of_cells_computes_each_as_a_cell_alone_does() {
    // One shape in a run of many cells and the same text in a cell alone at
    // four of its rows, so that a run's call, a program's and `Ctx`'s are held
    // to one answer.
    let shapes = [
        ("A", "C", "=EXP(ROW()/8)"),
        ("E", "G", "=LN(ROW())"),
        ("I", "K", "=LOG10(ROW())"),
        ("M", "O", "=LOG(ROW()+1,3)"),
        ("Q", "S", "=SQRT(ROW())"),
        ("U", "W", "=POWER(ROW(),1/3)"),
        ("Y", "AA", "=PI()*ROW()"),
    ];
    let alone = [1, 7, 33, 64];
    let mut grid = String::from("(sheet \"S\" visible)\n");
    for (run, single, text) in shapes {
        grid.push_str(&format!("(formula \"S\" \"{run}1:{run}64\" \"{text}\")\n"));
        for row in alone {
            grid.push_str(&format!("(formula \"S\" \"{single}{row}\" \"{text}\")\n"));
        }
    }
    let m = loaded(&grid);
    for (run, single, text) in shapes {
        for row in alone {
            assert_eq!(
                value(&m, &format!("{run}{row}")),
                value(&m, &format!("{single}{row}")),
                "{text} at row {row}"
            );
        }
    }
    // The runs at four of their rows, each the nearest double: e to an
    // eighth of the row, the row's two logarithms, the logarithm to the base
    // 3 of the row after, the row's square root and its cube root.
    let held = [
        (
            1,
            [1.1331484530668263, 0.0, 0.0, 0.6309297535714574, 1.0, 1.0],
        ),
        (
            7,
            [
                2.398875293967098,
                1.9459101490553132,
                0.8450980400142568,
                1.8927892607143724,
                2.6457513110645907,
                1.912931182772389,
            ],
        ),
        (
            8,
            [
                core::f64::consts::E,
                2.0794415416798357,
                0.9030899869919435,
                2.0,
                2.8284271247461903,
                2.0,
            ],
        ),
        (
            64,
            [
                2980.9579870417283,
                4.1588830833596715,
                1.806179973983887,
                3.79969104019072,
                8.0,
                // A third is a double under a third, and the power under 4 with it.
                3.9999999999999996,
            ],
        ),
    ];
    for (row, wants) in held {
        for ((run, _, text), want) in shapes.iter().zip(wants) {
            assert_eq!(
                value(&m, &format!("{run}{row}")),
                number(want),
                "{text} at row {row}"
            );
        }
        assert_eq!(
            value(&m, &format!("Y{row}")),
            number(core::f64::consts::PI * f64::from(row)),
            "row {row}"
        );
    }
}

#[test]
fn a_hand_s_functions_are_a_cell_s_numbers() {
    // What a program that is no formula calls (`calc::math`), held to the
    // cells of the same formulas over the same numbers, digit for digit:
    // a row a pair of numbers, a column a function.
    let pairs = [
        (2.0, 10.0),
        (0.5, 3.0),
        (1e22, 0.25),
        (1.0000001, 700.5),
        (123.456, -0.75),
        (6.02e23, 1.0 / 3.0),
        (1e-9, 2.5),
    ];
    let mut grid = String::from("(sheet \"S\" visible)\n");
    for (row, (x, y)) in pairs.iter().enumerate() {
        let row = row + 1;
        grid.push_str(&format!("(cell \"S\" \"A{row}\" {})\n", number(*x)));
        grid.push_str(&format!("(cell \"S\" \"B{row}\" {})\n", number(*y)));
        for (column, text) in [
            ("C", "=SIN(A{})"),
            ("D", "=COS(A{})"),
            ("E", "=EXP(B{})"),
            ("F", "=LN(A{})"),
            ("G", "=LOG10(A{})"),
            ("H", "=LOG(A{},B{}+2)"),
            ("I", "=A{}^B{}"),
            ("J", "=POWER(A{},B{})"),
            ("K", "=SQRT(A{})"),
        ] {
            let text = text.replace("{}", &row.to_string());
            grid.push_str(&format!("(formula \"S\" \"{column}{row}\" \"{text}\")\n"));
        }
    }
    let m = loaded(&grid);
    for (row, &(x, y)) in pairs.iter().enumerate() {
        let row = row + 1;
        for (column, hand) in [
            ("C", math::sin(x)),
            ("D", math::cos(x)),
            ("E", math::exp(y)),
            ("F", math::ln(x)),
            ("G", math::log10(x)),
            ("H", math::log(x, y + 2.0)),
            ("I", math::power(x, y)),
            ("J", math::power(x, y)),
            ("K", math::sqrt(x)),
        ] {
            assert!(hand.is_finite() && hand != 0.0, "{column}{row}: {hand}");
            assert_eq!(
                value(&m, &format!("{column}{row}")),
                number(hand),
                "{column}{row}"
            );
        }
    }
    // Where the cell holds an error a hand reads a NaN, whichever error it
    // is, and where the platform's own function answers a number too.
    for nothing in [
        math::ln(-1.0),
        math::ln(0.0),
        math::log10(0.0),
        math::log(8.0, -2.0),
        math::log(2.0, 0.0),
        math::log(8.0, 1.0),
        math::power(0.0, 0.0),
        math::power(0.0, -1.0),
        math::power(-8.0, 0.5),
        math::power(10.0, 309.0),
        math::exp(1000.0),
        math::sqrt(-1.0),
        math::sin(f64::INFINITY),
        math::cos(f64::NAN),
    ] {
        assert!(nothing.is_nan(), "{nothing}");
    }
    // A negative number's odd root is the cell's, as Excel takes it.
    assert_eq!(math::power(-8.0, 1.0 / 3.0), -2.0);
    assert_eq!(math::power(-32.0, 0.2), -2.0);
    // A zero has no sign, as a cell's has none.
    for zero in [
        math::sin(-0.0),
        math::sqrt(-0.0),
        math::power(-0.0, 3.0),
        math::power(-1e-200, 3.0),
        math::log(1.0, 0.5),
        math::ln(1.0),
        math::exp(-1000.0),
    ] {
        assert_eq!(zero.to_bits(), 0, "{zero}");
    }
}
