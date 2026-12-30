//! The evaluator and the functions seam (KERNEL.7, 2026-10-08).
//!
//! One formula at a time: an [`Expr`] against an [`Env`], the grid as the
//! cell being computed sees it, through a [`Ctx`] that carries the
//! [`Library`] of functions. The library is the seam: a function is a
//! Rust function registered under its upper-case name, strict (its
//! arguments evaluated first, as `SUM`'s are) or a form (its arguments
//! handed over unevaluated, as `IF`'s are, so that only the branch taken
//! is computed). The language registers its own functions
//! (`super::library`), the ones a cartridge rule needs on day one; a crate
//! above registers more through the same calls, `frazaro-core` Excel's
//! library by measurement, and an engine consumes the language's alone.
//!
//! What an operand is: a [`Value`], or an area, a rectangle of cells a
//! reference names, which a function such as `SUM` walks and which a
//! scalar operator reads as one cell when it is one cell. A range where
//! one value is wanted is not computed in this slice ([`Reason`]), as the
//! parser's page says. An error value is a value and propagates as Excel
//! propagates it, the left operand's first; it never refuses anything.

use std::borrow::Cow;
use std::cell::Cell as Counter;
use std::cmp::Ordering;
use std::collections::{BTreeMap, BTreeSet};

use crate::grid::{Kind, Model};
use crate::refers::shift_a1_references;
use crate::rows::quoted;
use crate::sheet::{strip_future_prefixes, RowSettings};

use super::array::{self, Array, Lifted};
use super::calls::Calls;
pub use super::calls::Function;
use super::dense::Dense;
use super::formula::{self, BinOp, Expr, RangeExpr, RefExpr};
use super::graph::{areas_found, clamped, places, Area, Areas, CellId, Extent, Names, Walked};
use super::index::Indexes;
use super::value::{round15_away, text_to_number, ErrorKind, Value};

/// Why a cell was not computed: the honest static label, named. A list that
/// may grow (KERNEL.8's decision 9).
#[derive(Clone, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Reason {
    /// A function the library does not hold, by name.
    Function(String),
    /// A construct this slice does not read, as written.
    Construct(String),
    /// The cell is in a cycle, or reads one.
    Cycle,
    /// A call too deep for the stack where it stands (KERNEL.29): the
    /// evaluation steps back to the outermost call, computes it there on a
    /// fresh stack and remembers it (`super::lambda`), so that no cell ever
    /// holds it.
    Deep,
}

impl Reason {
    /// The label as a datum: `(not-computed "FACT")`, `(not-computed cycle)`.
    pub fn spell(&self) -> String {
        match self {
            Reason::Function(name) | Reason::Construct(name) => {
                format!("(not-computed {})", quoted(name))
            }
            Reason::Cycle => "(not-computed cycle)".to_string(),
            Reason::Deep => "(not-computed \"a call too deep for the stack\")".to_string(),
        }
    }
}

/// What a formula cell holds after evaluation.
#[derive(Clone, Debug, PartialEq)]
pub enum Computed {
    Value(Value),
    NotComputed(Reason),
}

impl Computed {
    /// The datum a `value` or `calc` row prints.
    pub fn spell(&self) -> String {
        match self {
            Computed::Value(v) => v.spell(),
            Computed::NotComputed(r) => r.spell(),
        }
    }
}

/// An evaluated operand: one value, the cells a reference names, or an
/// array (KERNEL.8, slice f). `'e` is the life of the expression it was
/// evaluated from, whose text labels an area (KERNEL.25). A list that may
/// grow (KERNEL.8's decision 9).
#[derive(Clone, Debug, PartialEq)]
#[non_exhaustive]
pub enum Arg<'e> {
    Scalar(Value),
    Area {
        areas: Areas,
        /// The reference as written, for a label: borrowed from the parse,
        /// so that a reference evaluated costs no copy of its text, or owned
        /// when the parse was the evaluation's own, a defined name's text.
        written: Cow<'e, str>,
        /// The offset the reference was evaluated at (KERNEL.22, a shape at
        /// a cell other than its first), by which the label's text is moved
        /// before it is shown; (0, 0) everywhere else.
        moved: (i64, i64),
    },
    /// An array a formula computed: a constant, a range read whole where an
    /// array is wanted, a function's answer, or a lift over one of those
    /// (`super::array`).
    Array(Array),
    /// A function's value (KERNEL.29): a `LAMBDA`, called where it is
    /// handed, never a cell's value, which `#CALC!` stands for as a cell's
    /// answer and `#VALUE!` wherever else one value is wanted (Excel's save).
    Function(Function),
}

impl Arg<'_> {
    /// The operand with its label owned, to outlive the parse it was
    /// evaluated from.
    pub fn into_owned(self) -> Arg<'static> {
        match self {
            Arg::Scalar(v) => Arg::Scalar(v),
            Arg::Area {
                areas,
                written,
                moved,
            } => Arg::Area {
                areas,
                written: Cow::Owned(written.into_owned()),
                moved,
            },
            Arg::Array(a) => Arg::Array(a),
            Arg::Function(f) => Arg::Function(f),
        }
    }
}

/// How a function reads one of its parameters (KERNEL.8, slice f), Excel's
/// three classes as its documentation of each function and its saves show
/// them. The class decides two things: whether an array given lifts the
/// function over its values, and whether the argument's expression is
/// computed as an array even in a legacy formula.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Param {
    /// One value: an array given lifts the function, computed at each of
    /// its values (`LEN({"a","bc"})` is `{1,2}`), and so does a range in a
    /// formula read as arrays; a legacy formula meets a range at its cell.
    Value,
    /// A reference or an array, handed to the function whole: `SUM`'s,
    /// `COUNTIF`'s range.
    Range,
    /// An array: handed whole, and its expression computed as a dynamic
    /// formula computes one, a range where one value is wanted read whole,
    /// in a legacy formula too (`SUMPRODUCT((A1:A3>1)*B1:B3)`).
    Array,
    /// One value, forced so in a legacy formula, as Excel's own save of
    /// the arrays' fixture showed it: there the expression is computed as
    /// one value even inside an array parameter, a range met at the
    /// formula's cell, and an array given is its first value
    /// (`IFERROR({1,#N/A,3},0)` is 1, `VLOOKUP`'s index `{1,3}` its first
    /// column); a dynamic formula and a legacy array formula lift the
    /// function over it as over [`Param::Value`].
    Scalar,
    /// One value, forced so in a legacy formula and in a legacy array
    /// formula alike, as [`Param::Scalar`] is in a legacy formula: Excel's
    /// saves of `KERNEL.55`'s probe gave `HLOOKUP`'s and `VLOOKUP`'s value
    /// sought and match kind, and `INDEX`'s row and column of a reference
    /// and of an array (`lookups::index`), an array's first value in both
    /// (`SUM(INDEX(A1:A6,{1,2,3}))` is `INDEX(A1:A6,1)`, and
    /// `SUM(INDEX({10,20,30},{1,3}))` 10); a dynamic formula alone lifts the
    /// function over it.
    Forced,
}

/// A function's class of each parameter, by its place from 0, the last of a
/// list standing for every place after it.
pub type Classes = fn(usize) -> Param;

/// Every parameter one value: what [`Library::register`] gives.
pub fn values(_: usize) -> Param {
    Param::Value
}

/// Every parameter a reference or an array, handed whole: `SUM`'s.
pub fn ranges(_: usize) -> Param {
    Param::Range
}

/// Every parameter an array: `SUMPRODUCT`'s.
pub fn arrays(_: usize) -> Param {
    Param::Array
}

/// The grid as the cell being computed sees it: its reads of a grid, which
/// a door's [`super::Calc`] answers from its workbook and an engine's machine
/// from its own grid, which keeps no workbook to lend (KERNEL.49).
pub trait Env {
    /// A sheet's index by name, compared as Excel compares names, a twin's
    /// included.
    fn find_sheet(&self, name: &str) -> Option<usize>;
    /// A sheet's name, by index.
    fn sheet_name(&self, sheet: usize) -> Option<&str>;
    /// How many sheets the grid holds, an engine's twins among them.
    fn sheets(&self) -> usize;
    /// A sheet's rows with settings of their own, by number, which say the
    /// rows a filter may hide (`SUBTOTAL`, KERNEL.8).
    fn rows(&self, sheet: usize) -> Option<&BTreeMap<u32, RowSettings>>;
    /// The places of the cells a sheet holds inside an area, row by row, the
    /// area clamped to the sheet's extent ([`Env::extent`]): what a walk of
    /// the area visits, each cell then read through [`Env::read`]. An
    /// engine's machine walks a `.last` twin by its sheet's cells, at every
    /// one of which the twin holds a value, a formula's reason or nothing, so
    /// that a walk of a twin meets a reason where a walk of its sheet meets it.
    fn walk(&self, area: &Area) -> Walked<'_>;
    /// A cell's formula as a formula reads it (KERNEL.53): `None` for a cell
    /// holding none.
    fn written(&self, id: CellId) -> Option<Written<'_>>;
    /// The cell being computed.
    fn here(&self) -> CellId;
    /// A cell's value now: a constant as it stands, a formula's computed
    /// value, `Empty` for a cell with nothing; a formula not computed is
    /// the reason, which propagates.
    fn read(&self, id: CellId) -> Result<Value, Reason>;
    /// A sheet's used rectangle, cached by the caller.
    fn extent(&self, sheet: usize) -> Extent;
    /// The text of a defined name, resolved as `graph::Names::resolve`
    /// resolves it.
    fn name(&self, name: &str, scope: Option<usize>, home: usize) -> Option<&str>;
    /// The named function a name calls from a sheet, a defined name whose
    /// text is a `LAMBDA`, as the grid read it once (KERNEL.29), so that no
    /// evaluation parses a name's text where it stands, which may be as deep
    /// as a formula nests. `None`, its text parsed where it is called, unless
    /// an environment says otherwise.
    fn function(&self, _name: &str, _home: usize) -> Option<std::rc::Rc<formula::Lambda>> {
        None
    }
    /// A sheet's values kept as an array over its extent, when the
    /// environment keeps one (KERNEL.20: an engine's machine, for each
    /// `.last` twin; and since KERNEL.31 for each of its frame's own sheets
    /// its plan reads by a range or a run's moving cell, while none of their
    /// formulas holds a reason): each slot the value a read of its cell
    /// answers, or `Value::Empty` for a cell holding none, which a walk skips
    /// as a walk of the cells skips it; so a range of the sheet is walked by
    /// index and never cell by cell. `None`, a sheet walked through its
    /// cells, unless an environment says otherwise.
    fn dense(&self, _sheet: usize) -> Option<&Dense> {
        None
    }

    /// The cell being computed from now on, told by an evaluation of many
    /// cells at once before it computes at each (KERNEL.20, `super::vector`),
    /// so that [`Env::here`] answers it: an engine's machine keeps it as it
    /// keeps the cell it evaluates alone. Nothing, unless an environment
    /// says otherwise.
    fn enter(&self, _id: CellId) {}

    /// The indexes of the vectors the lookups and the criteria search, when
    /// the environment keeps them (KERNEL.8, `super::index`): an engine's
    /// machine, which tells them each cell that changes, and `Calc`, whose
    /// one pass changes none. `None`, every search a scan, unless an
    /// environment says otherwise.
    fn indexes(&self) -> Option<&Indexes> {
        None
    }

    /// Whether the formula of the cell being computed is a dynamic-array
    /// formula (KERNEL.8, slice b): one a host saved as an array formula,
    /// Excel 365's kind, or a row's word said (KERNEL.70), in which a range
    /// where one value is wanted is read
    /// whole as an array (slice f), an answer of many values being a spill,
    /// which `Calc` lays into the cells beside it (KERNEL.55) and an engine's
    /// machine labels at its cell until the item's fifth slice; a formula of
    /// the legacy kind intersects such a range with its cell instead
    /// ([`Ctx::one`]).
    /// `false`, the legacy kind, unless an environment says otherwise.
    fn dynamic(&self) -> bool {
        false
    }

    /// Whether the formula of the cell being computed is a legacy array
    /// formula (KERNEL.8, slice f), one entered with Ctrl+Shift+Enter: read
    /// as arrays as a dynamic formula is, its cell holding the first value
    /// of an answer of many. `false`, unless an environment says otherwise.
    fn array_formula(&self) -> bool {
        false
    }

    /// The cells a dynamic formula's anchor spilled into, as the environment
    /// computed them (KERNEL.55; `A1#`, `ANCHORARRAY`): its extent, or its own
    /// cell for an answer of one value, `#SPILL!` among them; or the reason
    /// its anchor was not computed. `None`, every `A1#` of a dynamic formula
    /// labelled a spill, unless an environment computes spills: `Calc` does,
    /// and an engine's machine at the item's fifth slice.
    fn spilled(&self, _anchor: CellId) -> Option<Result<Area, Reason>> {
        None
    }

    /// The block a legacy array formula fills, of which a cell is one
    /// (KERNEL.55; `A1#` of its anchor, as Excel's second save of the item's
    /// probe reads it, `Spills!A50` and `A51`): its range, its anchor the
    /// range's first cell, a formula of one cell its own. `None`, every `A1#`
    /// of a legacy array formula labelled, unless an environment lays blocks:
    /// `Calc` does, and an engine's machine since the item's fifth slice's
    /// fourth part, decision 7 in an engine.
    fn block(&self, _id: CellId) -> Option<Area> {
        None
    }
}

/// A formula as a formula reads it (KERNEL.53; KERNEL.49): its text where it
/// was written, a fill's cell's the fill's at its first cell, the file's
/// prefixes kept, and none for a fill's cell whose master its sheet has
/// lost; the cell's distance from there; and its kind.
#[derive(Clone, Copy, Debug)]
pub struct Written<'a> {
    pub(crate) text: Option<&'a str>,
    pub(crate) moved: (i64, i64),
    pub(crate) kind: Kind,
}

impl Written<'_> {
    /// The text as the formula bar shows it, without its `=`: moved to the
    /// cell first and its prefixes dropped after, as the reader does it
    /// ([`crate::sheet::formula_text`]'s rule); `None` where it has none.
    pub(crate) fn text(&self) -> Option<String> {
        let text = self.text?;
        Some(match self.moved {
            (0, 0) => strip_future_prefixes(text),
            (d_row, d_col) => strip_future_prefixes(&shift_a1_references(text, d_row, d_col)),
        })
    }

    /// Whether the formula is a legacy one, neither a dynamic-array formula
    /// nor a legacy array formula (KERNEL.8, slice f).
    pub(crate) fn legacy(&self) -> bool {
        self.kind == Kind::Plain
    }

    /// Whether the formula is a legacy array formula, entered with
    /// Ctrl+Shift+Enter.
    pub(crate) fn array(&self) -> bool {
        self.kind == Kind::Array
    }
}

/// A grid's formula as [`Written`] gives it, its text found where it was
/// written: a fill's cell's at the fill's first cell, by `masters`.
pub(crate) fn written_in<'a, M: Model + ?Sized>(model: &'a M, id: CellId) -> Option<Written<'a>> {
    Some(match model.formula(id)? {
        crate::grid::Formula::Own(text, kind) => Written {
            text: Some(text),
            moved: (0, 0),
            kind,
        },
        crate::grid::Formula::Fill(si) => {
            let found = model.master(id.0, si);
            Written {
                text: found.map(|(text, _, _)| text),
                moved: found.map_or((0, 0), |(_, row, col)| {
                    (
                        i64::from(id.1) - i64::from(row),
                        i64::from(id.2) - i64::from(col),
                    )
                }),
                kind: Kind::Plain,
            }
        }
    })
}

/// The cell of an area a legacy formula reads where one value is wanted,
/// implicit intersection (KERNEL.8, slice b; Microsoft's page "Implicit
/// intersection operator: @"): the area's cell in the row of the cell being
/// computed, for an area one column wide; in its column, for one a row
/// high; in both, for any other; `None` where that cell is not in the area,
/// which reads as `#VALUE!`. An area on another sheet is met by the same
/// row and column.
pub(crate) fn intersection(a: &Area, here: CellId) -> Option<CellId> {
    let (_, row, col) = here;
    let row = if a.top == a.bottom {
        a.top
    } else {
        (a.top..=a.bottom).contains(&row).then_some(row)?
    };
    let col = if a.left == a.right {
        a.left
    } else {
        (a.left..=a.right).contains(&col).then_some(col)?
    };
    Some((a.sheet, row, col))
}

/// A strict function: its arguments evaluated, a value or a reason out.
pub type Strict = fn(&Ctx<'_>, &[Arg<'_>]) -> Result<Value, Reason>;

/// A form: its arguments as written, an operand or a reason out, the operand
/// living as long as the arguments it was evaluated from.
pub type Form = for<'e> fn(&Ctx<'_>, &'e [Expr]) -> Result<Arg<'e>, Reason>;

/// A function answering an operand, an array as often as not (KERNEL.8,
/// slice f: `SEQUENCE`, `FILTER`, `TRANSPOSE`): its arguments evaluated by
/// its classes and handed over as they are, never lifted.
pub type Arrayed = fn(&Ctx<'_>, &[Arg<'_>]) -> Result<Arg<'static>, Reason>;

/// One of the language's own functions that an evaluation of many cells at
/// once computes by itself (`super::vector`), known by the name the
/// language's library registers it under: `IF` (KERNEL.20); the aggregates
/// and `NOT`, which it computes by the library's own rule and fold
/// (KERNEL.26, `super::library::Fold`); and the language's other functions,
/// which it computes by the library's own meaning of each (KERNEL.28). Any
/// other registration of the name replaces it, so that a crate above that
/// registers a meaning of its own has that meaning computed, cell by cell.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Known {
    /// `library::if_`.
    If,
    /// `SUM`, `MIN` and `MAX`: `library::Sum`, `Least` and `Most`.
    Sum,
    Min,
    Max,
    /// `AND` and `OR`: `library::All` and `Some_`.
    And,
    Or,
    /// `NOT`: `library::negated`.
    Not,
    /// `ABS`, `INT` and `SIN`: `library::abs_of`, `int_of` and `sin_of`.
    Abs,
    Int,
    Sin,
    /// `MOD`: `library::mod_of`.
    Mod,
    /// `ROW` and `COLUMN`: `library::placed`.
    Row,
    Column,
    /// `CHOOSE`: `library::chosen`.
    Choose,
    /// `INDEX` (KERNEL.8), a form answering a reference, which a run
    /// computes by itself as it computes `CHOOSE`, its row and column in
    /// lanes and the cell picked read at each cell, and a program lowers:
    /// `library::picked`.
    Index,
    /// `IFERROR` and `IFNA` (KERNEL.8), forms a run computes by itself as it
    /// computes `IF`: the value at every cell, the other at the cells whose
    /// value is an error.
    IfError,
    IfNa,
    /// `ISERROR` and `ISNA` (KERNEL.8), which a run calls at each cell and a
    /// program leaves to `Ctx`, an error being what they read and no
    /// register holds.
    IsError,
    IsNa,
    /// The information functions of one value (KERNEL.68), called at each cell
    /// and left to `Ctx` by a program as the error tests are.
    Information,
    /// The lookups and the criteria (KERNEL.8), called at each cell, each
    /// searching one of its operands by an index or a bisection
    /// ([`Known::searches`]).
    Match,
    XMatch,
    VLookup,
    HLookup,
    Lookup,
    CountIf,
    SumIf,
}

impl Known {
    /// Whether the function searches its `j`th operand, by an index or a
    /// bisection, rather than walking it whole at each cell (KERNEL.8): the
    /// census names such a read `keyed` where every `$` holds it.
    pub(crate) fn searches(self, j: usize) -> bool {
        match self {
            Known::Match | Known::XMatch | Known::VLookup | Known::HLookup | Known::Lookup => {
                j == 1
            }
            Known::CountIf => j == 0,
            Known::SumIf => j == 0 || j == 2,
            _ => false,
        }
    }
}

/// The functions a formula may call, by upper-case name: the seam. Every
/// function registered is a function of its arguments and of the cell it is
/// computed at, and of nothing else: no clock, no chance, no state of its
/// own. An engine's machine computes a cell again only when a cell it reads
/// has changed (KERNEL.20, `super::reach`), so a function that answered
/// differently over the same arguments would be computed once and kept.
/// `ISFORMULA` and `FORMULATEXT` (KERNEL.53) read the formula a cell their
/// reference names holds, which only a write changes, and a formula a write
/// changes is a change at the next frame whatever it computes, so that the
/// cells reading it compute again (KERNEL.69). A function that
/// reads a sheet's extent itself ([`Env::extent`]), beside the cells it
/// reads, is declared so ([`Library::declare_reads_extent`], KERNEL.56): a
/// value written beyond the extent, which it reads by no place, has it
/// computed again at the next frame.
#[derive(Clone, Default)]
pub struct Library {
    /// Each strict function, whether it is one an evaluation of many cells at
    /// once knows (KERNEL.26), and its parameters' classes (KERNEL.8, slice
    /// f).
    strict: BTreeMap<String, (Strict, Option<Known>, Classes)>,
    /// Each form, and whether it is one an evaluation of many cells at once
    /// knows (KERNEL.20).
    forms: BTreeMap<String, (Form, Option<Known>)>,
    /// Each function answering an operand, and its classes (KERNEL.8, slice
    /// f).
    arrayed: BTreeMap<String, (Arrayed, Classes)>,
    /// The functions declared to read a sheet's extent itself (KERNEL.56).
    extent: BTreeSet<String>,
    /// The functions declared to read what kind a value is, a function's
    /// among them (KERNEL.29).
    kinds: BTreeSet<String>,
}

impl Library {
    /// A library with nothing in it.
    pub fn empty() -> Library {
        Library::default()
    }

    /// The name as a key, every other kind's registration of it removed, so
    /// that a name holds one kind, and its declaration with them: a function
    /// registered again declares what it reads of its own.
    fn claim(&mut self, name: &str) -> String {
        let key = name.to_ascii_uppercase();
        self.strict.remove(&key);
        self.forms.remove(&key);
        self.arrayed.remove(&key);
        self.extent.remove(&key);
        self.kinds.remove(&key);
        key
    }

    /// Register a strict function, every parameter one value ([`values`]):
    /// an array given lifts it (KERNEL.8, slice f). A later registration of
    /// the same name replaces the earlier.
    pub fn register(&mut self, name: &str, f: Strict) {
        self.register_classed(name, f, values);
    }

    /// Register a strict function with its parameters' classes (KERNEL.8,
    /// slice f).
    pub fn register_classed(&mut self, name: &str, f: Strict, classes: Classes) {
        let key = self.claim(name);
        self.strict.insert(key, (f, None, classes));
    }

    /// Register a form.
    pub fn register_form(&mut self, name: &str, f: Form) {
        let key = self.claim(name);
        self.forms.insert(key, (f, None));
    }

    /// Register a function answering an operand, with its parameters'
    /// classes (KERNEL.8, slice f).
    pub fn register_arrayed(&mut self, name: &str, f: Arrayed, classes: Classes) {
        let key = self.claim(name);
        self.arrayed.insert(key, (f, classes));
    }

    /// Register one of the language's own forms as one an evaluation of
    /// many cells at once computes by itself (KERNEL.20).
    pub(crate) fn register_known(&mut self, name: &str, f: Form, known: Known) {
        let key = self.claim(name);
        self.forms.insert(key, (f, Some(known)));
    }

    /// Register one of the language's own strict functions as one an
    /// evaluation of many cells at once computes by itself, by the same rule
    /// and fold (KERNEL.26), with its parameters' classes.
    pub(crate) fn register_known_strict(
        &mut self,
        name: &str,
        f: Strict,
        known: Known,
        classes: Classes,
    ) {
        let key = self.claim(name);
        self.strict.insert(key, (f, Some(known), classes));
    }

    /// Declare that the function registered under that name reads a sheet's
    /// extent itself, as [`Env::extent`] answers it, beside the cells it
    /// reads (KERNEL.56): the language's approximate lookups, whose
    /// bisection is bounded by the extent, and its database functions, whose
    /// records end at the sheet's last row. An engine's machine computes a
    /// formula calling it again when the extent of a sheet the formula reads
    /// moves, which no cell it reads tells; one undeclared keeps its answer
    /// until a cell it reads changes. A registration of the name takes the
    /// declaration away, so a function is declared once it is registered.
    pub fn declare_reads_extent(&mut self, name: &str) {
        self.extent.insert(name.to_ascii_uppercase());
    }

    /// Whether the function of that name, without case, is declared to read
    /// a sheet's extent itself (KERNEL.56).
    pub fn reads_extent(&self, name: &str) -> bool {
        self.extent.contains(&*key(name))
    }

    /// Declare that the strict function of that name reads what kind its one
    /// value is, and so is handed a function's value as one (KERNEL.29): the
    /// information functions, which Excel's save answers of a `LAMBDA` as of a
    /// kind of its own, `TYPE`'s 128, where a function of values is `#VALUE!`.
    /// A registration of the name takes the declaration away.
    pub fn declare_reads_kinds(&mut self, name: &str) {
        self.kinds.insert(name.to_ascii_uppercase());
    }

    /// Whether the function of that name, without case, reads what kind its
    /// value is, a function's among them (KERNEL.29).
    pub fn reads_kinds(&self, name: &str) -> bool {
        self.kinds.contains(&*key(name))
    }

    /// The known function registered under that name, without case: a form
    /// or a strict function.
    pub(crate) fn known(&self, name: &str) -> Option<Known> {
        let key = key(name);
        match self.forms.get(&*key) {
            Some(&(_, known)) => known,
            None => self.strict.get(&*key).and_then(|&(_, known, _)| known),
        }
    }

    /// The strict function of that name, without case.
    pub fn strict(&self, name: &str) -> Option<Strict> {
        self.strict.get(&*key(name)).map(|&(f, _, _)| f)
    }

    /// The form of that name, without case.
    pub fn form(&self, name: &str) -> Option<Form> {
        self.forms.get(&*key(name)).map(|&(f, _)| f)
    }

    /// The function answering an operand of that name, without case.
    pub fn arrayed(&self, name: &str) -> Option<Arrayed> {
        self.arrayed.get(&*key(name)).map(|&(f, _)| f)
    }

    /// The classes of a strict function's or an arrayed one's parameters,
    /// without case; `None` for a form, which reads its own, or a name the
    /// library does not hold.
    pub fn classes(&self, name: &str) -> Option<Classes> {
        let key = key(name);
        match self.strict.get(&*key) {
            Some(&(_, _, classes)) => Some(classes),
            None => self.arrayed.get(&*key).map(|&(_, classes)| classes),
        }
    }

    /// A strict function with its known tag and its classes, at once.
    fn strict_entry(&self, name: &str) -> Option<(Strict, Option<Known>, Classes)> {
        self.strict.get(&*key(name)).copied()
    }

    /// A function answering an operand with its classes, at once.
    fn arrayed_entry(&self, name: &str) -> Option<(Arrayed, Classes)> {
        self.arrayed.get(&*key(name)).copied()
    }

    /// Whether the library holds a function of that name.
    pub fn has(&self, name: &str) -> bool {
        let wanted = key(name);
        self.strict.contains_key(&*wanted)
            || self.forms.contains_key(&*wanted)
            || self.arrayed.contains_key(&*wanted)
    }

    /// Every name the library holds, sorted.
    pub fn names(&self) -> Vec<&str> {
        let mut names: Vec<&str> = self
            .strict
            .keys()
            .chain(self.forms.keys())
            .chain(self.arrayed.keys())
            .map(String::as_str)
            .collect();
        names.sort_unstable();
        names
    }

    /// How many functions the library holds.
    pub fn len(&self) -> usize {
        self.strict.len() + self.forms.len() + self.arrayed.len()
    }

    /// Whether the library holds none.
    pub fn is_empty(&self) -> bool {
        self.len() == 0
    }
}

/// A name as the library keys it, in ASCII upper case: the name as it
/// stands when it holds no ASCII small letter, as a parsed call's name
/// never does (`formula.rs` upper-cases it), so that a lookup at every
/// evaluation makes no string (KERNEL.25).
fn key(name: &str) -> Cow<'_, str> {
    if name.bytes().any(|b| b.is_ascii_lowercase()) {
        Cow::Owned(name.to_ascii_uppercase())
    } else {
        Cow::Borrowed(name)
    }
}

/// How deep a name may read a name before `#NAME?`.
const NAME_DEPTH: u32 = 16;

/// The label of a dynamic formula whose answer is many values, and of its
/// spill read through `A1#` (KERNEL.55), until spills are computed.
pub(crate) const SPILL: &str = "a spill";

/// The construct a defined name leaves unread for a formula read at a sheet
/// (KERNEL.8, slice b): the first name the parse reads, or a name such a
/// name's text reads, as deep as an evaluation follows names, whose text the
/// parse does not read, and the construct that parse names; `None` where
/// every name it reaches is read, or is none the workbook defines, which an
/// evaluation answers `#NAME?`. What a load refuses with the constructs
/// (`calc-construct-not-read`), so that no cell of an engine's grid holds
/// the reason [`Ctx`] would label it with at a step.
pub(crate) fn unread_name<M: crate::grid::Model + ?Sized>(
    model: &M,
    names: &Names,
    e: &Expr,
    home: usize,
) -> Option<String> {
    fn go<M: crate::grid::Model + ?Sized>(
        model: &M,
        names: &Names,
        e: &Expr,
        home: usize,
        depth: u32,
    ) -> Option<String> {
        let mut found = None;
        e.each_read(&mut |read| {
            let formula::Read::Name { name, sheet } = read else {
                return;
            };
            if found.is_some() || depth >= NAME_DEPTH {
                return;
            }
            let scope = match sheet {
                None => None,
                Some(s) => match model.find_sheet(s) {
                    Some(i) => Some(i),
                    None => return,
                },
            };
            let Some(text) = names.resolve(name, scope, home) else {
                return;
            };
            found = match formula::parse(text) {
                Err(construct) => Some(construct),
                Ok(parsed) => go(model, names, &parsed, home, depth + 1),
            };
        });
        found
    }
    go(model, names, e, home, 0)
}

/// One cell's evaluation: the environment and the library.
pub struct Ctx<'a> {
    pub env: &'a dyn Env,
    pub lib: &'a Library,
    depth: Counter<u32>,
    /// The offset of the cell being computed from the cell its formula was
    /// read at: (0, 0) but in an engine's machine, which parses a shape once
    /// and evaluates it at each of its cells (KERNEL.22).
    pub(super) offset: Counter<(i64, i64)>,
    /// How many array parameters the expression being evaluated stands
    /// inside (KERNEL.8, slice f): above none, a range where one value is
    /// wanted is read whole, as a formula read as arrays reads one.
    pub(super) inside: Counter<u32>,
    /// What an evaluation of `LET` and `LAMBDA` keeps (KERNEL.29): the
    /// bindings in scope, the calls made and open, and the calls computed on
    /// a fresh stack (`super::calls`), made the first time an evaluation
    /// meets one, so that a context made for a cell that holds none, as a
    /// run makes one a cell, costs what it cost before them.
    pub(super) calls: std::cell::RefCell<Option<Box<Calls>>>,
    /// The level of nesting the formula or the body being evaluated began
    /// at, and how deep it nests (`super::calls`, [`Ctx::nests`]).
    pub(super) base: Counter<u32>,
    pub(super) span: Counter<u32>,
    /// Whether an evaluation is under way, so that the outermost [`Ctx::eval`]
    /// is the top a call too deep for the stack steps back to (KERNEL.29).
    pub(super) running: Counter<bool>,
}

impl<'a> Ctx<'a> {
    pub fn new(env: &'a dyn Env, lib: &'a Library) -> Ctx<'a> {
        Ctx::at(env, lib, 0, 0)
    }

    /// An evaluation of a formula read at another cell, `d_row` rows up and
    /// `d_col` columns left of the cell being computed: every reference the
    /// formula writes is moved by that much, as a filled formula's are, and
    /// the references inside a defined name's text are not, since a name
    /// does not move with the cell that reads it (KERNEL.22).
    pub fn at(env: &'a dyn Env, lib: &'a Library, d_row: i64, d_col: i64) -> Ctx<'a> {
        Ctx {
            env,
            lib,
            depth: Counter::new(0),
            offset: Counter::new((d_row, d_col)),
            inside: Counter::new(0),
            calls: std::cell::RefCell::new(None),
            base: Counter::new(0),
            span: Counter::new(super::calls::LEVELS),
            running: Counter::new(false),
        }
    }

    /// Whether the expression being evaluated reads a range where one value
    /// is wanted whole, as an array (KERNEL.8, slice f): in a dynamic formula,
    /// in a legacy array formula, and inside an array parameter of any
    /// formula; a legacy formula elsewhere meets the range at its cell.
    pub fn arrays(&self) -> bool {
        self.inside.get() > 0 || self.env.dynamic() || self.env.array_formula()
    }

    /// `f`, its expressions read as arrays, as inside an array parameter.
    pub fn as_arrays<T>(&self, f: impl FnOnce() -> T) -> T {
        self.inside.set(self.inside.get() + 1);
        let out = f();
        self.inside.set(self.inside.get() - 1);
        out
    }

    /// Whether the formula reads arrays by its kind, a dynamic formula or a
    /// legacy array formula, where every parameter of one value lifts; a
    /// legacy formula reads arrays only inside an array parameter.
    pub fn reads_arrays_by_kind(&self) -> bool {
        self.env.dynamic() || self.env.array_formula()
    }

    /// `f`, its expressions read as values, as outside every array
    /// parameter: a legacy formula meets a range at its cell.
    pub fn as_values<T>(&self, f: impl FnOnce() -> T) -> T {
        let held = self.inside.replace(0);
        let out = f();
        self.inside.set(held);
        out
    }

    /// An expression as one value by [`Param::Scalar`]'s reading in a
    /// legacy formula: computed as outside every array parameter, a range
    /// met at the formula's cell, an array its first value.
    pub fn forced(&self, e: &Expr) -> Result<Value, Reason> {
        self.as_values(|| match self.eval(e)? {
            Arg::Array(a) => Ok(a.get(0, 0).clone()),
            other => self.one(&other),
        })
    }

    /// The bindings of `LET` and `LAMBDA` in scope where the evaluation
    /// stands, replaced, and those it replaced (KERNEL.29).
    pub(super) fn swap_frame(
        &self,
        frame: Option<std::rc::Rc<super::calls::Frame>>,
    ) -> Option<std::rc::Rc<super::calls::Frame>> {
        let mut calls = self.calls.borrow_mut();
        match calls.as_mut() {
            Some(c) => std::mem::replace(&mut c.frame, frame),
            None => {
                // No bindings were in scope; none are made for none.
                if frame.is_some() {
                    let mut made = Box::<Calls>::default();
                    made.frame = frame;
                    *calls = Some(made);
                }
                None
            }
        }
    }

    /// Whether a parameter of this class lifts its function over an array
    /// given to it. A forced one is given an array in a dynamic formula alone,
    /// [`Ctx::argument`] forcing it to one value everywhere else (KERNEL.55).
    fn lifting(&self, class: Param) -> bool {
        match class {
            Param::Value | Param::Forced => true,
            Param::Scalar => self.reads_arrays_by_kind(),
            _ => false,
        }
    }

    /// An expression as an operand. The outermost evaluation on a context is
    /// its top (KERNEL.29, [`Ctx::top`]), where a call too deep for the stack
    /// where it stood is computed and the expression evaluated again.
    pub fn eval<'e>(&self, e: &'e Expr) -> Result<Arg<'e>, Reason> {
        if !self.running.get() {
            return self.top(e);
        }
        self.node(e)
    }

    /// An expression as an operand, the evaluation under way: one level of
    /// nesting's frame, as `eval`'s was (VLA.1).
    #[inline(always)]
    pub(super) fn node<'e>(&self, e: &'e Expr) -> Result<Arg<'e>, Reason> {
        match e {
            Expr::Number(v) => Ok(Arg::Scalar(Value::Number(*v))),
            Expr::Text(t) => Ok(Arg::Scalar(Value::Text(t.clone()))),
            Expr::Bool(b) => Ok(Arg::Scalar(Value::Bool(*b))),
            Expr::Error(k) => Ok(Arg::Scalar(Value::Error(*k))),
            Expr::Empty => Ok(Arg::Scalar(Value::Empty)),
            Expr::Array(a) => Ok(Arg::Array(a.clone())),
            Expr::Ref(r) => self.reference(r),
            Expr::Range(r) => self.range(r),
            Expr::Name { name, sheet } => self.named(name, sheet.as_deref()),
            Expr::Call(name, args) => self.call(name, args),
            Expr::Neg(x) => self.unary(x, |n| finite(-n)),
            // Unary plus returns its operand as it is, an area included.
            Expr::Pos(x) => self.eval(x),
            Expr::Percent(x) => self.unary(x, |n| finite(n / 100.0)),
            // One operator, as it always was; a chain of them goes round a
            // loop instead (VLA.1).
            Expr::Binary(op, l, r) if !matches!(**l, Expr::Binary(..)) => {
                let a = self.operand(l)?;
                let b = self.operand(r)?;
                Ok(self.operated(*op, a, b)?)
            }
            Expr::Binary(..) => self.chain(e),
            // KERNEL.29's, `super::lambda`.
            Expr::Local(l) => self.local(l),
            Expr::Let(l) => self.let_in(l),
            Expr::Lambda(l) => Ok(self.function_value(l)),
            Expr::Apply(a) => self.applied(a),
        }
    }

    /// A sign or a `%` over its operand, lifted over an array (KERNEL.8,
    /// slice f).
    fn unary(&self, x: &Expr, f: fn(f64) -> Value) -> Result<Arg<'static>, Reason> {
        let signed = |v: &Value| -> Result<Value, Reason> {
            Ok(match numeric(v)? {
                Ok(n) => f(n),
                Err(k) => Value::Error(k),
            })
        };
        match self.operand(x)? {
            Lifted::One(v) => Ok(Arg::Scalar(signed(&v)?)),
            Lifted::Many(a) => Ok(Arg::Array(array::lift1(&a, signed)?)),
        }
    }

    /// A binary operator over two operands, lifted where either is an array
    /// (KERNEL.8, slice f).
    fn operated(&self, op: BinOp, a: Lifted, b: Lifted) -> Result<Arg<'static>, Reason> {
        match (&a, &b) {
            (Lifted::One(x), Lifted::One(y)) => Ok(Arg::Scalar(operate(op, x, y)?)),
            _ => Ok(Arg::Array(array::lift2(&a, &b, |x, y| operate(op, x, y))?)),
        }
    }

    /// An expression as an operator reads it (KERNEL.8, slice f): one value,
    /// or an array, a range read whole where the expression is read as
    /// arrays and met at the cell where it is not.
    pub(crate) fn operand(&self, e: &Expr) -> Result<Lifted, Reason> {
        let arg = self.eval(e)?;
        self.lifted(arg)
    }

    /// An evaluated operand as an operator reads it, by the same rule.
    pub(crate) fn lifted(&self, arg: Arg<'_>) -> Result<Lifted, Reason> {
        match arg {
            Arg::Scalar(v) => Ok(Lifted::One(v)),
            Arg::Array(a) if a.is_single() => Ok(Lifted::One(a.get(0, 0).clone())),
            Arg::Array(a) => Ok(Lifted::Many(a)),
            // A function's value where an operator wants one value: `#VALUE!`,
            // Excel's save (KERNEL.29); a cell's answer alone is `#CALC!`.
            Arg::Function(_) => Ok(Lifted::One(Value::Error(ErrorKind::Value))),
            Arg::Area { ref areas, .. } => match &areas[..] {
                [a] if a.is_cell() => Ok(Lifted::One(self.env.read((a.sheet, a.top, a.left))?)),
                [a] if self.arrays() => Ok(Lifted::Many(self.area_array(a)?)),
                _ => Ok(Lifted::One(self.one(&arg)?)),
            },
        }
    }

    /// An area's values as an array, every place of it, an empty cell
    /// `Value::Empty` (KERNEL.8, slice f); an area past the limit labelled.
    pub fn area_array(&self, a: &Area) -> Result<Array, Reason> {
        let rows = u64::from(a.bottom - a.top) + 1;
        let columns = u64::from(a.right - a.left) + 1;
        let Ok((rows, columns)) = array::room(rows, columns)? else {
            // Never: an area holds a place.
            return Ok(Array::single(Value::Error(ErrorKind::Calc)));
        };
        let width = columns as usize;
        let mut values = vec![Value::Empty; (rows as usize) * width];
        let mut put = |row: u32, col: u32, v: Value| {
            values[((row - a.top) as usize) * width + (col - a.left) as usize] = v;
        };
        let extent = self.env.extent(a.sheet);
        if self.env.dense(a.sheet).is_some() {
            for (row, col) in places(extent, a) {
                put(row, col, self.env.read((a.sheet, row, col))?);
            }
        } else {
            for (row, col) in self.env.walk(a) {
                put(row, col, self.env.read((a.sheet, row, col))?);
            }
        }
        Ok(Array::new(rows, columns, values))
    }

    /// `:` between two expressions that answer references (KERNEL.8, slice
    /// f): the rectangle spanning both, on their one sheet; `#VALUE!` where
    /// either is no reference to one area or the two stand on two sheets, and
    /// an error either answers, that error. A range whose ends no plan can
    /// bound, a defined name's among them, is labelled, since the plan's
    /// edges are its reach (`formula::RangeExpr::reach`).
    fn range<'e>(&self, r: &'e RangeExpr) -> Result<Arg<'e>, Reason> {
        if r.reach.is_none() {
            return Err(Reason::Construct(
                "a range between computed ends".to_string(),
            ));
        }
        // A reach whose ends move apart bounds the range at the cell its
        // formula was read at alone: a shape's other cells are labelled.
        if !r.rigid && self.offset.get() != (0, 0) {
            return Err(Reason::Construct(
                "a range whose ends move apart".to_string(),
            ));
        }
        let left = self.eval(&r.left)?;
        let right = self.eval(&r.right)?;
        let one = |arg: &Arg<'_>| -> Result<Area, ErrorKind> {
            match arg {
                Arg::Area { areas, .. } if areas.len() == 1 => Ok(areas[0]),
                Arg::Scalar(Value::Error(k)) => Err(*k),
                _ => Err(ErrorKind::Value),
            }
        };
        let (a, b) = match (one(&left), one(&right)) {
            (Ok(a), Ok(b)) if a.sheet == b.sheet => (a, b),
            (Err(k), _) | (_, Err(k)) => return Ok(Arg::Scalar(Value::Error(k))),
            _ => return Ok(Arg::Scalar(Value::Error(ErrorKind::Value))),
        };
        let span = Area {
            sheet: a.sheet,
            top: a.top.min(b.top),
            left: a.left.min(b.left),
            bottom: a.bottom.max(b.bottom),
            right: a.right.max(b.right),
        };
        let mut written = crate::sheet::A1Range {
            top: span.top,
            left: span.left,
            bottom: span.bottom,
            right: span.right,
        }
        .text();
        if span.sheet != self.env.here().0 {
            if let Some(name) = self.env.sheet_name(span.sheet) {
                written = format!("{}!{written}", crate::rows::sheet_prefix(name));
            }
        }
        Ok(Arg::Area {
            areas: Areas::one(span),
            written: Cow::Owned(written),
            moved: (0, 0),
        })
    }

    /// A formula's answer as its cell holds it (KERNEL.8, slice f): one value
    /// as [`Ctx::one`] reads it; of an array of many, its first value in a
    /// legacy formula, as Excel's `@` takes it, and a spill in a dynamic one,
    /// labelled at its cell; of a range, in a legacy array formula, its first
    /// cell's, and of a range of many cells in a dynamic one a spill as well,
    /// one thing with one name (KERNEL.70). `Calc` computes a spill its plan
    /// bounds before it asks this (KERNEL.55, `Calc::spill`), and names one
    /// it does not a spill no plan bounds; an engine's machine labels each
    /// until the item's fifth slice.
    pub fn result(&self, arg: &Arg<'_>) -> Result<Value, Reason> {
        match arg {
            // A formula whose value is a function's, as Excel's `LAMBDA` in a
            // cell not called is (KERNEL.29).
            Arg::Function(_) => Ok(Value::Error(ErrorKind::Calc)),
            Arg::Array(a) if a.is_single() => Ok(a.get(0, 0).clone()),
            Arg::Array(_) if self.env.dynamic() => Err(Reason::Construct(SPILL.to_string())),
            Arg::Array(a) => Ok(a.get(0, 0).clone()),
            Arg::Area { areas, .. }
                if self.env.dynamic() && matches!(&areas[..], [a] if !a.is_cell()) =>
            {
                Err(Reason::Construct(SPILL.to_string()))
            }
            Arg::Area { areas, .. } if self.env.array_formula() => match &areas[..] {
                [a] => self.env.read((a.sheet, a.top, a.left)),
                _ => Ok(Value::Error(ErrorKind::Ref)),
            },
            _ => self.one(arg),
        }
    }

    /// A chain of binary operators (`1+2+3`, which Excel reads left to
    /// right) is a left spine; it is evaluated as the recursion would, the
    /// leftmost operand first and each link in turn, but with its right
    /// operands on a stack, so that a formula as long as Excel holds, 4,096
    /// links, needs no deeper stack than a short one (VLA.1). The first
    /// sixteen are held in place, so that a chain such as a neighbour count
    /// allocates nothing (KERNEL.25).
    fn chain<'e>(&self, e: &'e Expr) -> Result<Arg<'e>, Reason> {
        const NEAR: usize = 16;
        let mut near: [(BinOp, &Expr); NEAR] = [(BinOp::Add, e); NEAR];
        let mut far: Vec<(BinOp, &Expr)> = Vec::new();
        let mut links = 0;
        let mut left = e;
        while let Expr::Binary(op, l, r) = left {
            if links < NEAR {
                near[links] = (*op, r);
            } else {
                far.push((*op, r));
            }
            links += 1;
            left = l;
        }
        let mut acc = self.operand(left)?;
        for i in (0..links).rev() {
            let (op, r) = if i < NEAR { near[i] } else { far[i - NEAR] };
            let b = self.operand(r)?;
            acc = match (acc, b) {
                (Lifted::One(x), Lifted::One(y)) => Lifted::One(operate(op, &x, &y)?),
                // An array anywhere along the chain lifts the rest of it
                // (KERNEL.8, slice f).
                (x, y) => Lifted::Many(array::lift2(&x, &y, |p, q| operate(op, p, q))?),
            };
        }
        Ok(match acc {
            Lifted::One(v) => Arg::Scalar(v),
            Lifted::Many(a) => Arg::Array(a),
        })
    }

    /// An expression as one value: a scalar, or a reference to one cell;
    /// a reference to more is a construct this slice does not read.
    pub fn scalar(&self, e: &Expr) -> Result<Value, Reason> {
        let arg = self.eval(e)?;
        self.one(&arg)
    }

    /// An operand as one value, by the same rule; an array of many, its first
    /// value in a legacy formula, as Excel's `@` takes it ("If the value is an
    /// array, then pick the top-left value"), and labelled where the
    /// expression is read as arrays, which lifts the function wanting one
    /// value instead (KERNEL.8, slice f).
    pub fn one(&self, arg: &Arg<'_>) -> Result<Value, Reason> {
        match arg {
            Arg::Scalar(v) => Ok(v.clone()),
            // A function's value read as one value (KERNEL.29, Excel's save).
            Arg::Function(_) => Ok(Value::Error(ErrorKind::Value)),
            Arg::Array(a) if a.is_single() || !self.arrays() => Ok(a.get(0, 0).clone()),
            Arg::Array(_) => Err(Reason::Construct(
                "an array where one value is wanted".to_string(),
            )),
            Arg::Area {
                areas,
                written,
                moved,
            } => match &areas[..] {
                [a] if a.is_cell() => self.env.read((a.sheet, a.top, a.left)),
                // A legacy formula intersects the area with its cell, and a
                // span of sheets is `#REF!`, as Excel's save of the
                // intersection's fixture holds it (KERNEL.8, slice b); a
                // dynamic-array formula's range is an array, labelled.
                [a] if !self.env.dynamic() => self.intersect(a),
                _ if !self.env.dynamic() => Ok(Value::Error(ErrorKind::Ref)),
                _ if *moved == (0, 0) => Err(Reason::Construct(written.to_string())),
                // The label a moved text would show: the cell's own reference.
                _ => Err(Reason::Construct(crate::refers::shift_a1_references(
                    written, moved.0, moved.1,
                ))),
            },
        }
    }

    /// An area's cell at the cell being computed, by [`intersection`], read;
    /// `#VALUE!` where the area holds none there.
    pub fn intersect(&self, a: &Area) -> Result<Value, Reason> {
        match intersection(a, self.env.here()) {
            Some(id) => self.env.read(id),
            None => Ok(Value::Error(ErrorKind::Value)),
        }
    }

    /// A condition as `IF`, `IFS` and `NOT` read one: the operand as one
    /// value, then its truth value (`Value::truth`), a text read through a
    /// reference coerced as a typed one is. Measured: Excel's save of the
    /// subset fixture computes `IF(A6,1,2)` over the text `TRUE` as 1, and
    /// over the text `x` as `#VALUE!` (`scripts/recalc/subset_saved.xlsx`,
    /// `logic!C6` and `C3`). `AND` and `OR` read a reference as a range
    /// instead, skipping its texts (`logic!C13`).
    pub fn truth(&self, e: &Expr) -> Result<Result<bool, ErrorKind>, Reason> {
        Ok(self.scalar(e)?.truth())
    }

    /// [`Ctx::truth`] over an evaluated operand.
    pub fn truth_arg(&self, arg: &Arg<'_>) -> Result<Result<bool, ErrorKind>, Reason> {
        Ok(self.one(arg)?.truth())
    }

    /// Every cell the areas hold, in area order then row-major, to `f`;
    /// a cell nothing holds is skipped, as Excel skips it in a range. `f` is
    /// a type of its own and not a pointer, so that an aggregate's fold is
    /// compiled into the walk (KERNEL.25). A sheet the environment keeps as
    /// an array is walked by index over the sheet's extent, the same values
    /// in the same order (KERNEL.20), a reason answering where it stands
    /// (KERNEL.49); any other through the cells the environment walks for it
    /// ([`Env::walk`]).
    pub fn each<F>(&self, areas: &[Area], mut f: F) -> Result<(), Reason>
    where
        F: FnMut(Value) -> Result<(), Reason>,
    {
        for a in areas {
            if let Some(kept) = self.env.dense(a.sheet) {
                if let Some(a) = clamped(a, self.env.extent(a.sheet)) {
                    kept.each(&a, &mut f)?;
                }
                continue;
            }
            for (row, col) in self.env.walk(a) {
                let v = self.env.read((a.sheet, row, col))?;
                if v != Value::Empty {
                    f(v)?;
                }
            }
        }
        Ok(())
    }

    pub(super) fn reference<'e>(&self, r: &'e RefExpr) -> Result<Arg<'e>, Reason> {
        let home = self.env.here().0;
        let (d_row, d_col) = self.offset.get();
        match areas_found(|name| self.env.find_sheet(name), home, r, d_row, d_col) {
            Ok(areas) => Ok(Arg::Area {
                areas,
                written: Cow::Borrowed(&r.written),
                moved: (d_row, d_col),
            }),
            Err(k) => Ok(Arg::Scalar(Value::Error(k))),
        }
    }

    /// A defined name's value: its text parsed here and evaluated, so that
    /// an area it names carries its label owned, the parse being this
    /// call's own.
    fn named(&self, name: &str, sheet: Option<&str>) -> Result<Arg<'static>, Reason> {
        let home = self.env.here().0;
        let scope = match sheet {
            None => None,
            Some(s) => match self.env.find_sheet(s) {
                Some(i) => Some(i),
                None => return Ok(Arg::Scalar(Value::Error(ErrorKind::Ref))),
            },
        };
        // A name whose text is a `LAMBDA`, a named function read as a value
        // (KERNEL.29), read once an evaluation so that it is one function
        // however often it is read.
        if sheet.is_none() {
            if let Some(f) = self.named_function(name) {
                return Ok(Arg::Function(f));
            }
        }
        let Some(text) = self.env.name(name, scope, home) else {
            return Ok(Arg::Scalar(Value::Error(ErrorKind::Name)));
        };
        if self.depth.get() >= NAME_DEPTH {
            return Ok(Arg::Scalar(Value::Error(ErrorKind::Name)));
        }
        let parsed = formula::parse(text).map_err(Reason::Construct)?;
        // A name's references are where the name says, whatever cell reads
        // it, and no binding of the formula reading it is its (KERNEL.29).
        let offset = self.offset.replace((0, 0));
        let frame = self.swap_frame(None);
        self.depth.set(self.depth.get() + 1);
        let result = self.eval(&parsed).map(Arg::into_owned);
        self.depth.set(self.depth.get() - 1);
        self.swap_frame(frame);
        self.offset.set(offset);
        result
    }

    fn call<'e>(&self, name: &str, args: &'e [Expr]) -> Result<Arg<'e>, Reason> {
        if let Some(form) = self.lib.form(name) {
            return form(self, args);
        }
        if let Some((f, known, classes)) = self.lib.strict_entry(name) {
            // One argument or two, the counts a call mostly has, held on the
            // stack in a frame of their own (KERNEL.20), so that this frame,
            // which evaluation stacks once a level of nesting, holds no array
            // (`VLA.1`'s limits are pinned on a small stack); any other count
            // in a vector. Left to right, stopping at the first not computed.
            // A function that reads what kind its value is is handed a
            // function's value as one (KERNEL.29).
            let kinds = self.lib.reads_kinds(name);
            return match args {
                [a] => self.strict_one(f, known, classes, a, kinds),
                [a, b] => self.strict_two(f, classes, a, b, kinds),
                _ => self.strict_many(f, classes, args, kinds),
            };
        }
        if let Some((f, classes)) = self.lib.arrayed_entry(name) {
            let mut values = Vec::with_capacity(args.len());
            for (j, a) in args.iter().enumerate() {
                values.push(self.argument(classes(j), a)?);
            }
            return f(self, &values);
        }
        // A named function called by its name (KERNEL.29), where the inlining
        // has not written it in: with its arguments' values.
        if let Some(f) = self.named_function(name) {
            return self.call_named(&f, args);
        }
        Err(Reason::Function(name.to_string()))
    }

    /// An argument evaluated by its parameter's class (KERNEL.8, slice f): an
    /// array parameter's expression read as arrays, any other's as it stands.
    #[inline]
    pub fn argument<'e>(&self, class: Param, a: &'e Expr) -> Result<Arg<'e>, Reason> {
        match class {
            Param::Array => self.as_arrays(|| self.eval(a)),
            Param::Scalar | Param::Forced if self.forces(class) => Ok(Arg::Scalar(self.forced(a)?)),
            _ => self.eval(a),
        }
    }

    /// Whether an argument of this class is forced to one value where the
    /// formula stands: [`Param::Scalar`]'s outside a formula that reads arrays
    /// by its kind, [`Param::Forced`]'s outside a dynamic formula (KERNEL.55).
    /// Asked apart, so that [`Ctx::argument`], a frame the evaluator's recursion
    /// stands on, holds one case for both: an unoptimized build gave a second
    /// case 224 bytes more at every level.
    fn forces(&self, class: Param) -> bool {
        match class {
            Param::Scalar => !self.reads_arrays_by_kind(),
            Param::Forced => !self.env.dynamic(),
            _ => false,
        }
    }

    /// A strict call of one argument, the argument on the stack (KERNEL.20);
    /// `ROW` and `COLUMN` of a range read as arrays answer its rows' or its
    /// columns' numbers, and a function lifted where its value parameter is
    /// given an array (KERNEL.8, slice f).
    fn strict_one(
        &self,
        f: Strict,
        known: Option<Known>,
        classes: Classes,
        a: &Expr,
        kinds: bool,
    ) -> Result<Arg<'static>, Reason> {
        let x = self.argument(classes(0), a)?;
        if !kinds && matches!(x, Arg::Function(_)) {
            return Ok(Arg::Scalar(Value::Error(ErrorKind::Value)));
        }
        if let Some(k @ (Known::Row | Known::Column)) = known {
            if let Some(placed) = self.placed_many(k, &x) {
                return placed;
            }
        }
        if self.lifting(classes(0)) && self.lifts(&x) {
            return self.lifted_call(f, classes, vec![x]);
        }
        f(self, std::slice::from_ref(&x)).map(Arg::Scalar)
    }

    /// A strict call of two arguments, evaluated left to right, on the stack.
    fn strict_two(
        &self,
        f: Strict,
        classes: Classes,
        a: &Expr,
        b: &Expr,
        kinds: bool,
    ) -> Result<Arg<'static>, Reason> {
        let pair = [self.argument(classes(0), a)?, self.argument(classes(1), b)?];
        if !kinds && pair.iter().any(|v| matches!(v, Arg::Function(_))) {
            return Ok(Arg::Scalar(Value::Error(ErrorKind::Value)));
        }
        if (self.lifting(classes(0)) && self.lifts(&pair[0]))
            || (self.lifting(classes(1)) && self.lifts(&pair[1]))
        {
            return self.lifted_call(f, classes, pair.into());
        }
        f(self, &pair).map(Arg::Scalar)
    }

    /// A strict call of any other count of arguments, in a vector, and of a
    /// form that hands its call on to a strict function (`ADDRESS`, KERNEL.60).
    pub(crate) fn strict_many(
        &self,
        f: Strict,
        classes: Classes,
        args: &[Expr],
        kinds: bool,
    ) -> Result<Arg<'static>, Reason> {
        let mut values = Vec::with_capacity(args.len());
        for (j, a) in args.iter().enumerate() {
            values.push(self.argument(classes(j), a)?);
        }
        // A function's value handed to a function of values, which no such
        // function reads (KERNEL.29): `#VALUE!`, as one value read; a
        // function that reads what kind a value is sees it.
        if !kinds && values.iter().any(|v| matches!(v, Arg::Function(_))) {
            return Ok(Arg::Scalar(Value::Error(ErrorKind::Value)));
        }
        if values
            .iter()
            .enumerate()
            .any(|(j, v)| self.lifting(classes(j)) && self.lifts(v))
        {
            return self.lifted_call(f, classes, values);
        }
        f(self, &values).map(Arg::Scalar)
    }

    /// Whether an argument at a value parameter lifts its function: an
    /// array, or a range of many cells where the expression is read as
    /// arrays (KERNEL.8, slice f).
    #[inline]
    fn lifts(&self, v: &Arg<'_>) -> bool {
        match v {
            Arg::Array(_) => true,
            Arg::Area { areas, .. } => self.lifts_area(areas),
            Arg::Scalar(_) | Arg::Function(_) => false,
        }
    }

    /// A strict function lifted over the arrays its value parameters are
    /// given (KERNEL.8, slice f): computed at each place of the lift with
    /// each array's value there, `#N/A` where one does not reach; an array
    /// of one value handed over as that value.
    #[inline(never)]
    fn lifted_call(
        &self,
        f: Strict,
        classes: Classes,
        mut values: Vec<Arg<'_>>,
    ) -> Result<Arg<'static>, Reason> {
        let mut lifted: Vec<(usize, Array)> = Vec::new();
        for (j, v) in values.iter_mut().enumerate() {
            if !self.lifting(classes(j)) {
                continue;
            }
            match v {
                Arg::Array(a) if a.is_single() => *v = place_of_lift(a.get(0, 0)),
                Arg::Array(a) => lifted.push((j, a.clone())),
                Arg::Area { areas, .. } if self.lifts_area(areas) => {
                    let area = areas[0];
                    lifted.push((j, self.area_array(&area)?));
                }
                _ => {}
            }
        }
        if lifted.is_empty() {
            return f(self, &values).map(Arg::Scalar);
        }
        let (rows, columns) = array::shape_of(lifted.iter().map(|(_, a)| (a.rows(), a.columns())));
        let (rows, columns) = match array::room(u64::from(rows), u64::from(columns))? {
            Ok(rc) => rc,
            Err(k) => return Ok(Arg::Scalar(Value::Error(k))),
        };
        let mut out = Vec::with_capacity((rows as usize) * (columns as usize));
        for r in 0..rows {
            for c in 0..columns {
                let mut reached = true;
                for (j, a) in &lifted {
                    match a.at(r, c) {
                        Some(v) => values[*j] = place_of_lift(v),
                        None => {
                            reached = false;
                            break;
                        }
                    }
                }
                out.push(if reached {
                    f(self, &values)?
                } else {
                    Value::Error(ErrorKind::NA)
                });
            }
        }
        Ok(Arg::Array(Array::new(rows, columns, out)))
    }

    /// Whether a reference's areas lift a value parameter: one area of many
    /// cells, where the expression is read as arrays.
    fn lifts_area(&self, areas: &Areas) -> bool {
        matches!(&areas[..], [a] if !a.is_cell()) && self.arrays()
    }

    /// `ROW` or `COLUMN` of a range of many rows or columns where the
    /// expression is read as arrays (KERNEL.8, slice f): the numbers of its
    /// rows, a column of them, or of its columns, a row of them, as Excel's
    /// `ROW(A1:A3)` is `{1;2;3}` there; `None` for any other operand, which
    /// the function answers itself.
    fn placed_many(&self, known: Known, x: &Arg<'_>) -> Option<Result<Arg<'static>, Reason>> {
        let Arg::Area { areas, .. } = x else {
            return None;
        };
        let [a] = &areas[..] else {
            return None;
        };
        let (from, to) = if known == Known::Row {
            (a.top, a.bottom)
        } else {
            (a.left, a.right)
        };
        if from == to || !self.arrays() {
            return None;
        }
        let numbers: Vec<Value> = (from..=to).map(|n| Value::Number(f64::from(n))).collect();
        let count = numbers.len() as u32;
        Some(Ok(Arg::Array(if known == Known::Row {
            Array::new(count, 1, numbers)
        } else {
            Array::new(1, count, numbers)
        })))
    }

    /// Every value of an operand to `f`, in order (KERNEL.8, slice f): one
    /// value given directly, a reference's cells as [`Ctx::each`] walks them,
    /// an array's values row by row, an empty one skipped as an empty cell
    /// is. `direct` is told whether the value was given directly, which an
    /// aggregate coerces, or read out of a range or an array.
    pub fn each_value<F>(&self, arg: &Arg<'_>, mut f: F) -> Result<(), Reason>
    where
        F: FnMut(Value, bool) -> Result<(), Reason>,
    {
        match arg {
            Arg::Scalar(v) => f(v.clone(), true),
            Arg::Area { areas, .. } => self.each(areas, |v| f(v, false)),
            Arg::Array(a) => {
                for v in a.values() {
                    if *v != Value::Empty {
                        f(v.clone(), false)?;
                    }
                }
                Ok(())
            }
            Arg::Function(_) => f(Value::Error(ErrorKind::Value), true),
        }
    }
}

/// A place of a lift as a function's argument: its value, and an empty place
/// as an array of that one value, which [`Ctx::one`] reads as it reads an empty
/// cell and which no function takes for an argument left out, as Excel's save
/// of `ADDRESS`'s fixture reads one (KERNEL.60).
fn place_of_lift(v: &Value) -> Arg<'static> {
    match v {
        Value::Empty => Arg::Array(Array::single(Value::Empty)),
        v => Arg::Scalar(v.clone()),
    }
}

/// A result no cell can hold is `#NUM!`.
pub fn finite(v: f64) -> Value {
    if v == 0.0 {
        // No negative zero in a cell: Excel has none, and an empty sum is one.
        Value::Number(0.0)
    } else if v.is_finite() {
        Value::Number(v)
    } else {
        Value::Error(ErrorKind::Num)
    }
}

/// A binary operator over two values: the left operand's error first,
/// then the right's; arithmetic over the numbers each coerces to, `&` over
/// their texts, a comparison in Excel's order of kinds. Its arithmetic and
/// its comparison of two numbers are [`arithmetic`] and [`compares`] over
/// [`compare_numbers`], which an evaluation of many cells at once calls over
/// its lanes of numbers (KERNEL.26), so that each rule is written once. A
/// cell computes it through [`operate`], which labels what this answers
/// with the language's own reading: a comparison by size of two texts that
/// a character beyond Excel's known order decides, weighed here after the
/// known ones by its code point, and a text `&` cuts through a surrogate
/// pair, cut here before the pair.
pub fn binary(op: BinOp, a: &Value, b: &Value) -> Value {
    if let Value::Error(k) = a {
        return Value::Error(*k);
    }
    if let Value::Error(k) = b {
        return Value::Error(*k);
    }
    match op {
        BinOp::Add | BinOp::Sub | BinOp::Mul | BinOp::Div | BinOp::Pow => {
            let x = match a.number() {
                Ok(n) => n,
                Err(k) => return Value::Error(k),
            };
            let y = match b.number() {
                Ok(n) => n,
                Err(k) => return Value::Error(k),
            };
            arithmetic(op, x, y)
        }
        // Cut to Excel's 32,767 units, as its save holds `&` (KERNEL.8,
        // slice c).
        BinOp::Concat => match (a.text(), b.text()) {
            (Ok(s), Ok(t)) => Value::Text(super::texts::cut_to_most(s + &t).0),
            (Err(k), _) | (_, Err(k)) => Value::Error(k),
        },
        _ => Value::Bool(compares(op, compare(a, b))),
    }
}

/// [`binary`] as a cell computes it (KERNEL.8, slices c and d): arithmetic
/// over two values as [`numeric`] reads them, a text holding a digit no
/// rule reads labelled; a comparison by size of two texts, an empty value
/// among them as `""`, that a character beyond Excel's known order decides
/// is labelled (`order::sized`), and a text `&` would cut through a
/// surrogate pair at its 32,767th unit, where Excel keeps half a character,
/// is labelled (`texts::halved`). The evaluator's operators and a lane's
/// call it, so that a run answers as a cell alone does.
pub(crate) fn operate(op: BinOp, a: &Value, b: &Value) -> Result<Value, Reason> {
    if matches!(a, Value::Error(_)) || matches!(b, Value::Error(_)) {
        return Ok(binary(op, a, b));
    }
    match op {
        BinOp::Add | BinOp::Sub | BinOp::Mul | BinOp::Div | BinOp::Pow => {
            let x = match numeric(a)? {
                Ok(n) => n,
                Err(k) => return Ok(Value::Error(k)),
            };
            let y = match numeric(b)? {
                Ok(n) => n,
                Err(k) => return Ok(Value::Error(k)),
            };
            return Ok(arithmetic(op, x, y));
        }
        BinOp::Lt | BinOp::Gt | BinOp::Le | BinOp::Ge => {
            if let Some((x, y)) = texts_of(a, b) {
                return Ok(Value::Bool(compares(op, super::order::sized(x, y)?)));
            }
        }
        BinOp::Concat => {
            if let (Ok(s), Ok(t)) = (a.text(), b.text()) {
                return match super::texts::cut_to_most(s + &t) {
                    (t, true) => Ok(Value::Text(t)),
                    (_, false) => Err(super::texts::halved()),
                };
            }
        }
        _ => {}
    }
    Ok(binary(op, a, b))
}

/// A value read as a number by arithmetic, by `VALUE` and by the date
/// functions (KERNEL.8, slice d): as [`Value::number`] reads it, but a text
/// holding a digit that no rule of the language reads labelled (`a
/// locale's number`), since a host reads `"1,000"` and `"1/1/2026"` by its
/// locale, where any other text is `#VALUE!` (the owner's decision,
/// 2026-10-20).
pub(crate) fn numeric(v: &Value) -> Result<Result<f64, ErrorKind>, Reason> {
    match v {
        Value::Text(t) => match text_to_number(t) {
            Some(n) => Ok(Ok(n)),
            None if t.bytes().any(|b| b.is_ascii_digit()) => {
                Err(Reason::Construct("a locale's number".to_string()))
            }
            None => Ok(Err(ErrorKind::Value)),
        },
        v => Ok(v.number()),
    }
}

/// Two operands as the texts a comparison orders: two texts, or a text and
/// an empty value, which is `""` beside a text.
fn texts_of<'v>(a: &'v Value, b: &'v Value) -> Option<(&'v str, &'v str)> {
    match (a, b) {
        (Value::Text(x), Value::Text(y)) => Some((x, y)),
        (Value::Empty, Value::Text(y)) => Some(("", y)),
        (Value::Text(x), Value::Empty) => Some((x, "")),
        _ => None,
    }
}

/// An arithmetic operator over two numbers (`+`, `-`, `*`, `/`, `^`).
#[inline]
pub(crate) fn arithmetic(op: BinOp, x: f64, y: f64) -> Value {
    match op {
        BinOp::Add => finite(x + y),
        BinOp::Sub => finite(x - y),
        BinOp::Mul => finite(x * y),
        BinOp::Div => {
            if y == 0.0 {
                Value::Error(ErrorKind::Div0)
            } else {
                finite(x / y)
            }
        }
        _ => power(x, y),
    }
}

/// Whether a comparison operator holds of how its operands compare.
#[inline]
pub(crate) fn compares(op: BinOp, ordering: Ordering) -> bool {
    match op {
        BinOp::Eq => ordering == Ordering::Equal,
        BinOp::Ne => ordering != Ordering::Equal,
        BinOp::Lt => ordering == Ordering::Less,
        BinOp::Gt => ordering == Ordering::Greater,
        BinOp::Le => ordering != Ordering::Greater,
        _ => ordering != Ordering::Less,
    }
}

/// How two numbers compare under Excel's comparison operators and its
/// criteria (KERNEL.8): equal where they are equal to fifteen significant
/// digits, as Excel's save of the lookups' fixture holds `0.1+0.2=0.3` TRUE
/// and `COUNTIF` of `0.1+0.2` against 0.3 one (`Criteria!H30`, `H32`), and
/// otherwise by value, as rounding to fifteen digits never reverses an
/// order. A number exactly half way between two numbers of fifteen digits
/// is the one further from 0 (`round15_away`, AXM.14), as Excel's own `=`
/// holds it. Two numbers apart by more than [`NEAR`] of the larger, or of two
/// signs, are further apart than fifteen digits can merge (two numbers
/// merged differ by at most a unit of their fifteenth digit, 10^-14 of the
/// larger), so that only the rare pair near enough is rounded, out of line.
/// The lookups compare exactly ([`exact_order`]).
#[inline]
pub(crate) fn compare_numbers(x: f64, y: f64) -> Ordering {
    let o = exact_order(x, y);
    if o != Ordering::Equal && near(x, y) {
        to_fifteen_digits(x, y, o)
    } else {
        o
    }
}

/// How near two numbers stand, as a share of the larger, for fifteen digits
/// to merge them: ten times the most they can differ by.
const NEAR: f64 = 1e-13;

/// Whether two numbers stand near enough for fifteen digits to merge them:
/// a superset, which [`to_fifteen_digits`] decides, the sum of their sizes
/// standing for the larger as plain arithmetic, and larger.
#[inline]
fn near(x: f64, y: f64) -> bool {
    (x - y).abs() <= NEAR * (x.abs() + y.abs())
}

/// Whether [`compare_numbers`] might answer otherwise than
/// [`exact_order`]: two numbers unequal and [`near`] each other.
#[inline]
pub(crate) fn may_merge(x: f64, y: f64) -> bool {
    (x != y) & near(x, y)
}

/// The bounds a number `y` is compared by over a lane (KERNEL.8): a number
/// under the first is less than `y` and one over the second greater, to
/// fifteen digits as exactly; one between them is `y`, or is compared again
/// by [`compare_numbers`]. [`NEAR`] of `y` either side, which holds every
/// number fifteen digits could merge with it, since such a number differs
/// from `y` by at most 10^-14 of the larger of the two.
#[inline]
pub(crate) fn near_bounds(y: f64) -> (f64, f64) {
    let reach = NEAR * y.abs();
    (y - reach, y + reach)
}

/// [`compare_numbers`] of two numbers [`near`] each other.
#[cold]
#[inline(never)]
fn to_fifteen_digits(x: f64, y: f64, o: Ordering) -> Ordering {
    if round15_away(x) == round15_away(y) {
        Ordering::Equal
    } else {
        o
    }
}

/// How two numbers compare exactly, by value: the lookups' order and their
/// equality, as Excel's save of the lookups' fixture finds no `0.1+0.2`
/// for 0.3 by `MATCH` or `VLOOKUP` exactly (`Criteria!H31`, `H33`).
#[inline]
pub(crate) fn exact_order(x: f64, y: f64) -> Ordering {
    x.partial_cmp(&y).unwrap_or(Ordering::Equal)
}

/// `^` as Excel has it: `0^0` is `#NUM!`, `0` to a negative power is
/// `#DIV/0!`, and a negative base to a power that is no whole number is
/// `#NUM!` but for the roots Excel takes of one ([`odd_root`]); past them the
/// language's own power (`super::power`, KERNEL.77), the double nearest the
/// true power, the same bits natively and in a browser's module.
pub(crate) fn power(x: f64, y: f64) -> Value {
    if x == 0.0 && y == 0.0 {
        return Value::Error(ErrorKind::Num);
    }
    if x == 0.0 && y < 0.0 {
        return Value::Error(ErrorKind::Div0);
    }
    if x < 0.0 && odd_root(y) {
        // The size's own power, negative, by the power as it is given and
        // not by the third it stands beside.
        return finite(-super::power::pow(-x, y));
    }
    finite(super::power::pow(x, y))
}

/// Every root Excel takes of a negative number is under this, 2^31 - 1: its
/// save refuses that root and the one of 2^31 + 1, takes the 100,001st, and
/// asks of none between ([`odd_root`]).
const ROOTS_END: f64 = 2_147_483_647.0;

/// Whether a power is a root Excel takes of a negative number: one over an
/// odd whole number, as near as Excel tells two numbers apart, which is
/// fifteen significant digits ([`compare_numbers`]). So `(-8)^(1/3)` is -2,
/// `(-8)^0.2` the fifth root and `(-8)^0.333333333333333` a root too, where
/// `(-8)^0.33333333333333` is `#NUM!`, as `(-8)^(1/2)` and `(-8)^(2/3)` are:
/// no even root, and no power but a root. A power of 1 or -1 is such a root
/// and answers as it did.
///
/// The rule is Excel 365's as one save shows it (KERNEL.77;
/// `scripts/recalc/elementary_saved.xlsx`, 2026-12-24, the Functions sheet's
/// columns K and L, 96 powers of a negative base by `POWER` and by `^`):
/// every power Excel answers there is one of these, and every one it refuses
/// is none. What that save does not ask is the language's judgment, each
/// held by a test so that a change of it is seen: where the rule ends
/// between a reciprocal that fifteen digits merge with its whole number and
/// one a few parts in 10^15 further, the roots from the 100,003rd to the one
/// under [`ROOTS_END`], and a power that fifteen digits merge with 1 or -1.
fn odd_root(y: f64) -> bool {
    let reciprocal = 1.0 / y;
    let root = reciprocal.round();
    // A whole number under 2^31 is its own size as a `u64`, and a NaN is
    // under nothing.
    root.abs() < ROOTS_END
        && root.abs() as u64 & 1 == 1
        && compare_numbers(reciprocal, root) == Ordering::Equal
}

/// Excel's order of kinds in a comparison: every number is less than every
/// text, every text less than every truth value; two numbers equal to
/// fifteen significant digits are equal ([`compare_numbers`]); two texts in
/// Excel's order of texts, case aside, a character beyond its known order
/// weighed after the known ones by its code point (`super::order`, KERNEL.8);
/// an empty cell is 0, `""` or FALSE, whichever the other side is.
pub fn compare(a: &Value, b: &Value) -> Ordering {
    use Value::*;
    match (a, b) {
        (Empty, Empty) => Ordering::Equal,
        (Empty, Number(y)) => 0.0f64.partial_cmp(y).unwrap_or(Ordering::Equal),
        (Number(x), Empty) => x.partial_cmp(&0.0).unwrap_or(Ordering::Equal),
        (Empty, Text(t)) => {
            if t.is_empty() {
                Ordering::Equal
            } else {
                Ordering::Less
            }
        }
        (Text(t), Empty) => {
            if t.is_empty() {
                Ordering::Equal
            } else {
                Ordering::Greater
            }
        }
        (Empty, Bool(y)) => false.cmp(y),
        (Bool(x), Empty) => x.cmp(&false),
        (Number(x), Number(y)) => compare_numbers(*x, *y),
        (Text(x), Text(y)) => super::order::compare(x, y).order,
        (Bool(x), Bool(y)) => x.cmp(y),
        _ => rank(a).cmp(&rank(b)),
    }
}

fn rank(v: &Value) -> u8 {
    match v {
        Value::Number(_) | Value::Empty => 0,
        Value::Text(_) => 1,
        Value::Bool(_) => 2,
        Value::Error(_) => 3,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn operators_coerce_as_excel_does() {
        let n = |v: f64| Value::Number(v);
        let t = |s: &str| Value::Text(s.to_string());
        assert_eq!(binary(BinOp::Add, &t("5"), &n(1.0)), n(6.0));
        assert_eq!(
            binary(BinOp::Add, &t("x"), &n(1.0)),
            Value::Error(ErrorKind::Value)
        );
        assert_eq!(binary(BinOp::Mul, &Value::Bool(true), &n(3.0)), n(3.0));
        assert_eq!(binary(BinOp::Add, &Value::Empty, &n(1.0)), n(1.0));
        assert_eq!(
            binary(BinOp::Div, &n(1.0), &n(0.0)),
            Value::Error(ErrorKind::Div0)
        );
        assert_eq!(
            binary(BinOp::Div, &n(1.0), &Value::Empty),
            Value::Error(ErrorKind::Div0)
        );
        assert_eq!(
            binary(BinOp::Pow, &n(0.0), &n(0.0)),
            Value::Error(ErrorKind::Num)
        );
        assert_eq!(
            binary(BinOp::Pow, &n(0.0), &n(-1.0)),
            Value::Error(ErrorKind::Div0)
        );
        assert_eq!(binary(BinOp::Pow, &n(-8.0), &n(1.0 / 3.0)), n(-2.0));
        assert_eq!(
            binary(BinOp::Pow, &n(-8.0), &n(0.5)),
            Value::Error(ErrorKind::Num)
        );
        assert_eq!(binary(BinOp::Pow, &n(2.0), &n(10.0)), n(1024.0));
        assert_eq!(
            binary(BinOp::Mul, &n(1e308), &n(10.0)),
            Value::Error(ErrorKind::Num)
        );
        assert_eq!(binary(BinOp::Concat, &n(1.0), &n(2.0)), t("12"));
        assert_eq!(
            binary(BinOp::Concat, &Value::Bool(true), &Value::Empty),
            t("TRUE")
        );
        assert_eq!(binary(BinOp::Concat, &n(0.1 + 0.2), &t("")), t("0.3"));
        // The left error first.
        assert_eq!(
            binary(
                BinOp::Add,
                &Value::Error(ErrorKind::NA),
                &Value::Error(ErrorKind::Div0)
            ),
            Value::Error(ErrorKind::NA)
        );
    }

    #[test]
    fn comparisons_follow_excel_s_order_of_kinds() {
        let n = |v: f64| Value::Number(v);
        let t = |s: &str| Value::Text(s.to_string());
        let yes = Value::Bool(true);
        assert_eq!(binary(BinOp::Eq, &t("ABC"), &t("abc")), yes);
        assert_eq!(binary(BinOp::Lt, &n(1e9), &t("")), yes);
        assert_eq!(binary(BinOp::Gt, &Value::Bool(false), &t("zzz")), yes);
        assert_eq!(binary(BinOp::Eq, &Value::Empty, &n(0.0)), yes);
        assert_eq!(binary(BinOp::Eq, &Value::Empty, &t("")), yes);
        assert_eq!(binary(BinOp::Eq, &Value::Empty, &Value::Bool(false)), yes);
        assert_eq!(binary(BinOp::Ne, &n(1.0), &t("1")), yes);
        assert_eq!(binary(BinOp::Le, &n(2.0), &n(2.0)), yes);
        assert_eq!(binary(BinOp::Ge, &n(1.0), &n(2.0)), Value::Bool(false));
        // KERNEL.8, as Excel's save holds them: two numbers equal to
        // fifteen digits are equal, and a letter's case beyond ASCII is no
        // difference.
        let no = Value::Bool(false);
        assert_eq!(binary(BinOp::Eq, &n(0.1 + 0.2), &n(0.3)), yes);
        assert_eq!(binary(BinOp::Ne, &n(0.1 + 0.2), &n(0.3)), no);
        assert_eq!(binary(BinOp::Lt, &n(0.3), &n(0.1 + 0.2)), no);
        assert_eq!(binary(BinOp::Le, &n(0.1 + 0.2), &n(0.3)), yes);
        assert_eq!(binary(BinOp::Eq, &n(0.3), &n(0.3000000000001)), no);
        assert_eq!(binary(BinOp::Eq, &t("É"), &t("é")), yes);
        assert_eq!(binary(BinOp::Eq, &t("é"), &t("e")), no);
        // KERNEL.8, slice c, as Excel's save of the text fixture holds them:
        // its order of texts, `ß` and `ss` one.
        assert_eq!(binary(BinOp::Eq, &t("ß"), &t("ss")), yes);
        assert_eq!(binary(BinOp::Lt, &t("~"), &t("a")), yes);
        assert_eq!(binary(BinOp::Lt, &t("coop"), &t("co-op")), yes);
        assert_eq!(binary(BinOp::Lt, &Value::Empty, &t("-")), yes);
    }

    #[test]
    fn arithmetic_labels_a_text_a_locale_reads() {
        // KERNEL.8, slice d, the owner's decision: a text holding a digit no
        // rule reads is a locale's number, labelled; a text holding none is
        // `#VALUE!`, as is a text an operator reads not; an error first.
        let n = |v: f64| Value::Number(v);
        let t = |s: &str| Value::Text(s.to_string());
        let locale = Err(Reason::Construct("a locale's number".to_string()));
        assert_eq!(operate(BinOp::Add, &t("1,000"), &n(1.0)), locale);
        assert_eq!(operate(BinOp::Mul, &n(2.0), &t("1/1/2026")), locale);
        assert_eq!(operate(BinOp::Add, &t("5"), &n(1.0)), Ok(n(6.0)));
        assert_eq!(
            operate(BinOp::Add, &t("abc"), &t("1,000")),
            Ok(Value::Error(ErrorKind::Value))
        );
        assert_eq!(
            operate(BinOp::Add, &t("1,000"), &Value::Error(ErrorKind::NA)),
            Ok(Value::Error(ErrorKind::NA))
        );
        assert_eq!(
            binary(BinOp::Add, &t("1,000"), &n(1.0)),
            Value::Error(ErrorKind::Value)
        );
        assert_eq!(numeric(&Value::Bool(true)), Ok(Ok(1.0)));
        assert_eq!(numeric(&Value::Empty), Ok(Ok(0.0)));
    }

    #[test]
    fn a_cell_labels_what_binary_answers_by_the_language_s_reading() {
        let t = |s: &str| Value::Text(s.to_string());
        let unknown = Err(super::super::order::unknown());
        // A comparison by size a character beyond the table decides.
        assert_eq!(operate(BinOp::Lt, &t("ø"), &t("o")), unknown);
        assert_eq!(operate(BinOp::Ge, &t("a\u{2013}"), &t("a")), unknown);
        assert_eq!(binary(BinOp::Lt, &t("o"), &t("ø")), Value::Bool(true));
        // Equality, a difference before the character, and an error first
        // are answered.
        assert_eq!(operate(BinOp::Eq, &t("ø"), &t("o")), Ok(Value::Bool(false)));
        assert_eq!(operate(BinOp::Le, &t("Ø"), &t("ø")), Ok(Value::Bool(true)));
        assert_eq!(
            operate(BinOp::Lt, &t("aø"), &t("bø")),
            Ok(Value::Bool(true))
        );
        assert_eq!(
            operate(BinOp::Lt, &Value::Error(ErrorKind::NA), &t("ø")),
            Ok(Value::Error(ErrorKind::NA))
        );
        // `&` cut to 32,767 units, and through a pair labelled.
        let x = t(&"x".repeat(32_767));
        assert_eq!(operate(BinOp::Concat, &x, &t("y")), Ok(x.clone()));
        let pairs = t(&"\u{1F600}".repeat(16_383));
        assert_eq!(
            operate(BinOp::Concat, &pairs, &t("\u{1F600}")),
            Err(super::super::texts::halved())
        );
        assert_eq!(binary(BinOp::Concat, &pairs, &t("\u{1F600}")), pairs);
    }

    #[test]
    fn two_numbers_compare_as_their_fifteen_digits_do() {
        // KERNEL.8: the comparison's shortcut never decides a pair that
        // rounding to fifteen digits would merge. Numbers of every
        // magnitude a double holds, each against the 300 doubles above it
        // and below it, and against 0 and its own negation: equal exactly
        // where their fifteen digits are, and otherwise ordered by value.
        let mut state = 0x9E37_79B9_7F4A_7C15u64;
        let mut next = || {
            state = state.wrapping_add(0x9E37_79B9_7F4A_7C15);
            let mut z = state;
            z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
            z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
            z ^ (z >> 31)
        };
        let mut merged = 0usize;
        for i in 0..600 {
            let x = match i % 4 {
                0 => f64::from_bits(next() & 0x7FEF_FFFF_FFFF_FFFF),
                1 => (next() % 1_000_000) as f64 / 1_000.0,
                2 => 0.1 * (next() % 100) as f64 + 0.2,
                _ => -f64::from_bits(next() & 0x7FEF_FFFF_FFFF_FFFF) * 1e-200,
            };
            let mut others = vec![0.0, -x, round15_away(x)];
            let mut up = x;
            let mut down = x;
            for _ in 0..300 {
                up = f64::from_bits(up.to_bits() + 1);
                down = f64::from_bits(down.to_bits().wrapping_sub(1));
                others.push(up);
                others.push(down);
            }
            let rx = round15_away(x);
            for y in others.into_iter().filter(|y| y.is_finite()) {
                let want = if rx == round15_away(y) {
                    Ordering::Equal
                } else {
                    x.partial_cmp(&y).unwrap()
                };
                assert_eq!(compare_numbers(x, y), want, "{x:e} against {y:e}");
                assert_eq!(compare_numbers(y, x), want.reverse(), "{y:e} against {x:e}");
                merged += usize::from(want == Ordering::Equal && x != y);
            }
        }
        assert!(merged > 5_000, "the pairs merged: {merged}");
    }

    #[test]
    fn a_half_at_the_sixteenth_digit_is_the_fifteen_digits_above_it() {
        // AXM.14: Excel 365's own `=`, `<` and `>`, asked on 2026-12-28 about
        // each number here that stands half way between two numbers of
        // fifteen digits: it is equal to the one above and greater than the
        // one below, whether its fifteenth digit is even (the first, the
        // fourth and the three fractions) or odd (the second and the third),
        // and the doubles either side of it go to the nearer.
        use Ordering::{Equal, Greater, Less};
        let read = |text: &str| text.parse::<f64>().unwrap();
        for (half, below, above) in [
            (
                1_000_000_000_000_005.0,
                1_000_000_000_000_000.0,
                1_000_000_000_000_010.0,
            ),
            (
                1_000_000_000_000_015.0,
                1_000_000_000_000_010.0,
                1_000_000_000_000_020.0,
            ),
            (
                1_234_567_890_123_455.0,
                1_234_567_890_123_450.0,
                1_234_567_890_123_460.0,
            ),
            (
                9_007_199_254_740_985.0,
                9_007_199_254_740_980.0,
                9_007_199_254_740_990.0,
            ),
            (
                1_234_567_890_123.125,
                read("1234567890123.12"),
                read("1234567890123.13"),
            ),
            (
                123_456_789_012.312_5,
                read("123456789012.312"),
                read("123456789012.313"),
            ),
            (
                12_345.0 / 65_536.0,
                read("0.188369750976562"),
                read("0.188369750976563"),
            ),
        ] {
            assert_eq!(compare_numbers(half, above), Equal, "{half:?}");
            assert_eq!(compare_numbers(half, below), Greater, "{half:?}");
            assert_eq!(compare_numbers(below, above), Less, "{half:?}");
            let over = f64::from_bits(half.to_bits() + 1);
            let under = f64::from_bits(half.to_bits() - 1);
            assert_eq!(compare_numbers(over, above), Equal, "{over:?}");
            assert_eq!(compare_numbers(over, below), Greater, "{over:?}");
            assert_eq!(compare_numbers(under, below), Equal, "{under:?}");
            assert_eq!(compare_numbers(under, above), Less, "{under:?}");
            // Under 0 the same, by its size: asked of no Excel yet.
            assert_eq!(compare_numbers(-half, -above), Equal, "-{half:?}");
            assert_eq!(compare_numbers(-half, -below), Less, "-{half:?}");
        }
    }

    #[test]
    fn the_library_is_keyed_without_case_and_a_name_holds_one_kind() {
        let mut lib = Library::empty();
        fn one(_: &Ctx<'_>, _: &[Arg]) -> Result<Value, Reason> {
            Ok(Value::Number(1.0))
        }
        fn two<'e>(_: &Ctx<'_>, _: &'e [Expr]) -> Result<Arg<'e>, Reason> {
            Ok(Arg::Scalar(Value::Number(2.0)))
        }
        lib.register("one", one);
        lib.register_form("Two", two);
        assert!(lib.has("ONE") && lib.has("two"));
        assert_eq!(lib.names(), vec!["ONE", "TWO"]);
        assert!(lib.strict("one").is_some() && lib.form("one").is_none());
        lib.register_form("one", two);
        assert!(lib.strict("one").is_none() && lib.form("one").is_some());
        assert_eq!(lib.len(), 2);
    }

    #[test]
    fn a_name_is_upper_cased_only_when_that_would_change_it() {
        // KERNEL.25: a parsed call's name, already in upper case, is looked
        // up as it stands; any other has its ASCII letters upper-cased first,
        // so a letter outside ASCII keeps its case, as it always has.
        fn one(_: &Ctx<'_>, _: &[Arg]) -> Result<Value, Reason> {
            Ok(Value::Number(1.0))
        }
        assert!(matches!(key("SUM"), Cow::Borrowed("SUM")));
        assert!(matches!(key("ÄRGER"), Cow::Borrowed("ÄRGER")));
        assert_eq!(key("Sum"), "SUM");
        assert_eq!(key("ärger"), "äRGER");
        let mut lib = Library::empty();
        lib.register("Ärger", one);
        lib.register("sum", one);
        assert_eq!(lib.names(), vec!["SUM", "ÄRGER"]);
        for (name, found) in [
            ("SUM", true),
            ("Sum", true),
            ("sum", true),
            ("ÄRGER", true),
            ("Ärger", true),
            ("ärger", false),
            ("äRGER", false),
        ] {
            assert_eq!(lib.strict(name).is_some(), found, "{name}");
            assert_eq!(lib.has(name), found, "{name}");
            assert!(lib.form(name).is_none(), "{name}");
        }
    }

    #[test]
    fn a_negative_number_has_the_roots_excel_takes() {
        // Excel 365's own answers, the owner's save of 2026-12-24
        // (`scripts/recalc/elementary_saved.xlsx`, the Functions sheet's
        // columns K and L): the powers of -8 it answers with a number, and
        // the powers it refuses with #NUM!.
        let third = 1.0 / 3.0;
        let fifth = 1.0 / 5.0;
        // 2^-52: a third's double is 2^-54 from the next, a fifth's 2^-55.
        let e = f64::EPSILON;
        let taken = [
            third,
            fifth,
            1.0 / 7.0,
            1.0 / 9.0,
            1.0 / 11.0,
            1.0 / 13.0,
            1.0 / 15.0,
            1.0 / 21.0,
            // One over each of these four is not its whole number in doubles.
            1.0 / 49.0,
            1.0 / 93.0,
            1.0 / 99.0,
            1.0 / 103.0,
            1.0 / 1001.0,
            1.0 / 100_001.0,
            -third,
            -1.0 / 7.0,
            -1.0 / 49.0,
            0.2,
            0.04,
            0.008,
            // A third to fifteen digits, then the doubles beside a third and
            // beside a fifth.
            0.333333333333333,
            third + e / 4.0,
            third - e / 4.0,
            third + e / 2.0,
            third + e,
            fifth + e / 8.0,
            fifth - e / 8.0,
        ];
        let refused = [
            0.5,
            0.25,
            1.0 / 6.0,
            0.125,
            0.001,
            -0.5,
            2.0 / 3.0,
            3.0 / 5.0,
            0.6,
            0.4,
            0.3,
            0.7,
            1.5,
            2.5,
            -2.5,
            3.0 / 7.0,
            5.0 / 3.0,
            third + 1.0,
            // A third to fourteen digits, and to fewer.
            0.33333333333333,
            0.3333333333333,
            0.333333333333,
            0.3333333333,
            0.33333333,
            0.333333,
            0.3333,
            0.33,
            // Sixteen doubles past a third, and further: by 2^-50, 2^-48,
            // 2^-46, 2^-44, 2^-40, 2^-36, 2^-30 and 2^-20.
            third + e * 4.0,
            third + e * 16.0,
            third + e * 64.0,
            third + e * 256.0,
            third + e * 4096.0,
            third + e * 65536.0,
            third + e * 4_194_304.0,
            third + e * 4_294_967_296.0,
            0.199999999999999,
            0.2000000000001,
            // Roots too great: of 2^31 - 1, of 2^31 + 1 and of 2^53 - 1.
            1.0 / 2_147_483_647.0,
            1.0 / 2_147_483_649.0,
            1.0 / 9_007_199_254_740_991.0,
        ];
        let num = Value::Error(ErrorKind::Num);
        for y in taken {
            assert!(odd_root(y), "{y}");
            // The size's own power, negative, by the power as it is given.
            let size = crate::calc::power::pow(8.0, y);
            assert_eq!(power(-8.0, y), Value::Number(-size), "{y}");
            assert!(size > 0.0 && size.is_finite(), "{y}");
            // And a positive base's power is what it was.
            assert_eq!(power(8.0, y), Value::Number(size), "{y}");
        }
        for y in refused {
            assert!(!odd_root(y), "{y}");
            assert_eq!(power(-8.0, y), num, "{y}");
        }
        // Each the double nearest the true root, as decimal arithmetic of
        // many digits reads it; Excel's own stand a double or two from these
        // and agree to its fifteen digits.
        let n = |v: f64| Value::Number(v);
        assert_eq!(power(-8.0, third), n(-2.0));
        assert_eq!(power(-8.0, -third), n(-0.5));
        assert_eq!(power(-8.0, fifth), n(-1.5157165665103982));
        assert_eq!(power(-27.0, third), n(-3.0));
        assert_eq!(power(-32.0, 0.2), n(-2.0));
        assert_eq!(power(-1.0, third), n(-1.0));
        assert_eq!(power(-2.0, third), n(-1.2599210498948732));
        assert_eq!(power(-0.001, third), n(-0.10000000000000002));
        assert_eq!(power(-8.0, 0.333333333333333), n(-1.9999999999999984));
        assert_eq!(power(-1e300, third), n(-9.999999999999872e99));
        // A whole power is what it was, the two that are roots among them.
        assert_eq!(power(-2.0, 3.0), n(-8.0));
        assert_eq!(power(-2.0, 2.0), n(4.0));
        assert_eq!(power(-3.0, -2.0), n(1.0 / 9.0));
        assert_eq!(power(-8.0, 1.0), n(-8.0));
        assert_eq!(power(-8.0, -1.0), n(-0.125));
        // Nothing has no root to refuse, and no sign.
        assert_eq!(power(0.0, third), n(0.0));
        assert_eq!(power(-0.0, third), n(0.0));
    }

    #[test]
    fn what_excel_s_save_does_not_ask_of_a_root_is_held_as_it_stands() {
        // The language's judgment, at the three places the save of
        // 2026-12-24 asks nothing of. The greatest root is the one under
        // 2^31 - 1, the least it refuses.
        assert!(odd_root(1.0 / 100_003.0));
        assert!(odd_root(1.0 / 2_147_483_645.0));
        assert!(odd_root(-1.0 / 2_147_483_645.0));
        assert!(!odd_root(1.0 / 2_147_483_647.0));
        // A reciprocal is a whole number where Excel's fifteen digits merge
        // the two, and no nearer or further: the save takes 3.000000000000003
        // for 3 and refuses 2.999999999999992.
        assert!(odd_root(1.0 / 3.000000000000004));
        assert!(!odd_root(1.0 / 3.000000000000006));
        // A power that fifteen digits merge with 1 is the first root.
        assert!(odd_root(0.9999999999999999));
        assert_eq!(
            power(-8.0, 0.9999999999999999),
            Value::Number(-7.999999999999998)
        );
        // No number that is not finite is a root, nor a power of no size.
        for y in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY, 0.0, 5e-324] {
            assert!(!odd_root(y), "{y}");
        }
    }
}
