<#
check_recalc_golden.ps1 - the core reproduces the recalc goldens whole; each
golden's line count and its agree count never go down; the fixed order and
the verdict pins hold in the golden itself; the study's workbooks agree.

WHY: KERNEL.7 computes a workbook's formulas in the language's evaluator
(vla-lang/src/calc/) under Excel's library (core/src/excel.rs), the declared
subset, and `frazaro calc` prints each formula cell's computed value against
the value the host saved into the file, with a verdict: agree, differ or
unchecked. That is the treaty's twelfth oracle (conformance/README.md, the
amendment of 2026-10-08 for KERNEL.7): the goldens under scripts/recalc/ are
the door's own output, and the one fixture Excel 365 itself saved,
scripts/reflect/saved.xlsx, is the row whose every verdict must be agree.
The VBA reference has no recalculation of its own, Excel is its evaluator,
so Excel's saved values are the reference (CALLOSUM section 7, decision 3),
under one stated tolerance, fifteen significant digits, Excel's documented
precision. What this check holds is that the evaluator never drifts from
what agreed without a regenerated golden committed beside the change, and
that a second implementation prints the same lines.

ALSO HELD, read off each golden itself: its line count, as a floor that
never goes down; its agree count, likewise, where a fixture carries cached
values; the fixed order the amendment fixes - every cycle row first, then
one calc row per formula cell, a sheet's rows together and in row-major
order within it, each row sheet, address, the formula, the computed value
(a datum, or (not-computed "<name>") or (not-computed cycle)), the cached
value (a datum or none) and the verdict; and the pin each fixture earns:
the Excel-saved fixture every row agree, a fixture whose cached values a
script computed (two lineages of evaluation) no row differ, and the door's
own build, which holds the value of every formula it computes (KERNEL.20's
fifth slice, the values folded at build time), every computed row agreeing
and every row not computed holding none, but a #CALC! answer, which the
file holds only as a rich value and the build writes with none (KERNEL.8,
its sixth slice, after Excel repaired the cached ones).

THE STUDY'S WORKBOOKS (scripts/study/, KERNEL.3) are instruments held by
their own check and not treaty fixtures, so no golden is stored for them;
what is held here is their agreement alone: with a door, `frazaro calc
<workbook> --counts` must show at least the agree count below and no
differ, the PowerShell evaluator that wrote their cached values and the Rust
one agreeing on every formula. SKIPPED without a door, and SKIPPED while
scripts/study/ is not in the tree (KERNEL.3 lands it); held from the day it
is, and a workbook missing from a present folder fails.

WHAT IT RUNS: `<impl> calc <fixture>`, the contract's own command, on the
built door at target/debug/frazaro.exe (or target/release), or on -Impl
when given; its stdout is compared to the golden after line endings are
normalized to LF and trailing blank lines dropped, and the first differing
line is named with both texts. A tree with no door says SKIPPED for that
half and exits 0, as check_view_golden.ps1 does, since CI always has it;
the floors, the order and the pins are checked either way.

-Control proves the check on fakes written to a scratch directory: one that
prints the golden of each fixture and the study's agreement counts (must
pass every row); one that changes one value in the first calc row it prints
and reports one differ (must fail every golden row naming line 1 and every
study row); a copy of the saved golden with one agree turned to differ (the
pin must fail it); a copy with a cycle row appended after the calc rows
(the order pin must fail it, and pass the golden as it is); and a copy of
the build golden with one computed value its file does not hold (the built
pin alone must fail it, the golden as it is passing).

House style (tools/check_*.ps1): PowerShell 5.1, host-free, no Excel, no
COM, no network; exit 0 clean, exit 1 with every problem named. ASCII only,
since a BOM-less .ps1 is read as ANSI by PowerShell 5.1.

Usage:  powershell -File tools\check_recalc_golden.ps1
        powershell -File tools\check_recalc_golden.ps1 -Impl C:\path\to\frazaro.exe
        powershell -File tools\check_recalc_golden.ps1 -Control
#>
param(
    [string]$Impl = '',
    [switch]$Control
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot

# --- the goldens, their floors and their pins ---------------------------------
# 2026-10-08, KERNEL.7: saved 5 (Excel 365's save of the first build golden:
# the three arithmetic formulas, the shared children and IFS, every row
# agree); fixture 29 (the reader's fixture, every reference kind: 23 agree,
# six not computed and named - a structured reference, SEQUENCE, INDIRECT,
# a link into another workbook, OFFSET, a range where one value is wanted;
# no differ); build_fixture 5 (the core's own build, no cached values, every
# row none unchecked); opendocument 29 (the fixture written again in ODF's
# terms, read through the OpenDocument reader: 24 agree, five not computed,
# no differ); subset 106 (the declared subset's fixture, scripts/recalc/
# subset.txt built by the door, one formula per function and per coercion
# claimed, no cached values); subset_saved 106 (the owner's save of it from
# Excel 365, 2026-10-08: 102 agree, none differing, the four it does not
# compute named - VLOOKUP, CONCATENATE, the cell reading VLOOKUP, and the
# range where one value is wanted; it corrected two rules the evening it
# was saved, a number's General spelling and a text read through a
# reference in a logical test); edges 16 (scripts/recalc/edges.txt built by
# the door, the boundaries those two corrections chose, no cached values
# until an Excel save of it, edges_saved.xlsx, joins this table at
# no-differ). Raise a floor when a regenerated golden is longer; lower it
# only with a regenerated golden that is shorter, and say why.
# 2026-10-10, KERNEL.20's fifth slice: a fresh build holds the value of
# every formula it computes, so the door's three builds, build_fixture,
# subset and edges, were built again and their rows agree with the values
# the build folded: 5, 102 and 16 agree, the subset's four not computed
# holding none; their pin is 'built' and their agree floors rose from 0.
# 2026-10-18, KERNEL.8's first slice: the subset's VLOOKUP and the cell
# reading it computed, so subset and subset_saved agree 104 (the owner's save
# held to both, as the slice predicted); and lookups 165, the lookups'
# fixture built by the door (scripts/recalc/lookups.txt), 161 agreeing with
# the values it folded and four labelled holding none (LOOKUP's results read
# past their end, INDEX's pick of many cells twice, SUMIF's sum range smaller
# than its range), pinned 'built' until the owner's save of it,
# lookups_saved.xlsx, joins this table at no-differ.
# 2026-10-19, KERNEL.8's first slice: the owner's Excel 365 save of it,
# lookups_saved 165 at no-differ, 160 agree and five labelled; it corrected
# seven rules (MATCH's -1 a walk, XMATCH's mode 3 taken, `<>` of a number,
# an empty criterion 0, SUMIF's error at a row met alone, a case beyond
# ASCII, two numbers equal to fifteen digits), so the build was made again
# and its agree floor lowered 161 to 160: XMATCH(30,...,3), which agreed
# with the #VALUE! the build folded, is labelled now, holding none.
# 2026-10-19, KERNEL.8's second slice, implicit intersection: the subset's
# IF(A1>5,A1:A2,0) met at its cell, #VALUE! as in Excel's save, so subset and
# subset_saved agree 105, the subset built again; and intersect 31, the
# intersection's fixture built by the door (scripts/recalc/intersect.txt), 28
# agreeing with the values it folded and three dynamic-array formulas whose
# ranges are arrays labelled holding none, pinned 'built' until the owner's
# save of it, intersect_saved.xlsx, joins this table at no-differ. Excel's
# first save (30 rows, 18 agreeing) read a build older than the writer's
# _xlfn.SINGLE as a function of no add-in, #NAME?, and a span of sheets as
# #REF!: built again with the prefix, a span #REF!, and SINGLE over a span
# beside it, 31 and 28. Excel's second save, intersect_saved 31 at
# no-differ, 28 agree and the three arrays unchecked beside the values
# Excel spilled; it writes @ bare where a legacy formula's top holds it.
# 2026-10-19, KERNEL.8's third slice, the text functions: the subset's
# CONCATENATE("a","b") computed, "ab" as Excel's save holds it, so subset
# and subset_saved agree 106, the subset built again; and texts 357, the
# text functions' fixture built by the door (scripts/recalc/texts.txt), 185
# agreeing with the values it folded, an empty text among them (the reader
# taking `t="str"` and an empty `<v>` for one), nine labelled (a cut
# through a surrogate pair, a wildcard
# over one, a locale's number, a code page's character and code) and the
# Order sheet's 163 ranks, SUMPRODUCT's, labelled, pinned 'built' until the
# owner's save of it, texts_saved.xlsx, joins this table.
# 2026-10-20, the third slice folded to Excel's save, which differed in 17
# rows: Excel counts a character, an emoji one, so the cuts through a pair
# and the wildcard over one compute; a count is read down to the whole
# number below it, LEFT(text,-0.5) #VALUE!; LOWER("I with a dot") is i; & and
# CONCATENATE cut at 32,767 units; and texts order as Excel's ranks say
# (vla-lang's calc::order). texts built again, 190 agreeing and 167
# labelled (four of the slice's, the 163 ranks); texts_saved 357 at
# no-differ, its 190 computed agreeing with Excel's.
# 2026-10-20, KERNEL.8's fourth slice, the dates: dates 1310, the date
# functions' fixture built by the door (scripts/recalc/dates.txt), 1290
# agreeing with the values it folded and 20 labelled (a locale's number in
# a date function and in arithmetic, DATEVALUE, TIMEVALUE, TODAY and NOW
# named), pinned 'built' until the owner's save of it, dates_saved.xlsx,
# joins this table.
# 2026-10-20, the fourth slice folded to Excel's first save, which differed
# in 25 rows: DATE's parts floored and the year its months reach held, a
# date's parts read from the serial rounded to the second, February 1900
# 28 days to EOMONTH and EDATE, WORKDAY's days and TIME's parts floored,
# TIME's fraction as Excel takes it, DATEDIF's "YD" from the start's day,
# 1900 no leap year to YEARFRAC, WEEKNUM's type 22. Built again with 51
# formulas after the 297, the edges the fold chose, for Excel's second
# save: dates 1361, 1341 agreeing and the 20 labelled.
# 2026-10-20, Excel's second save: of the 297 two rows answered otherwise
# than in its first, DATE(10000,-11,1) and WEEKNUM(data!A1,22), so their
# edges are labelled (a year outside the calendar its months carry back,
# WEEKNUM's types past 21), the probes' 24 rows of them with them; serial
# 60 not February's end to YEARFRAC, its basis by its floor, and DATEDIF's
# "YD" held to the month's end in the year before. Built again with 11
# formulas after the 348, "YD"'s and the two edges' again, for its third
# save: dates 1372, 1324 agreeing (the floor lowered from 1341, 28 rows
# now labelled) and 48 labelled.
# 2026-10-20, Excel's third save: "YD" from 22 June 1988 to 11 May 2012 is
# 323, where the build made 324, and the one reading of all fourteen of the
# three saves' "YD" answers walks the months past the years from the
# start's own month in its own year, then adds "MD"'s days; and
# WEEKNUM(data!A1,22) #NUM! and 1 within the one save. Built again with five
# formulas after the 359, where that walk parts from the anniversary's,
# for its fourth: dates 1377, 1329 agreeing and 48 labelled.
# 2026-10-20, Excel's fourth save, the last by the stop rule stated before
# it: the five agree, and the owner's save of the fixture, dates_saved.xlsx,
# joins this table, dates_saved 1377 at no-differ, its 1329 computed
# agreeing with Excel's to the bit and the 48 labelled.
# 2026-10-20, KERNEL.8's fifth slice, the aggregates by criteria: criteria
# 228, the fixture built by the door (scripts/recalc/criteria.txt), 225
# agreeing with the values it wrote and 3 labelled (an average range
# smaller than its range, a criterion of no field, a computed criterion),
# pinned 'built' until the owner's save of it, criteria_saved.xlsx, joins
# this table; Excel's first save folded (a tilde with no wildcard, a
# criteria range of one row, a whole column's records, DGET of an empty
# cell) and six rows added for its second. Excel's second save, the last
# by the stop rule stated before the first: two rows of MATCH, whose tilde
# keeps Excel's documented reading, folded, and the owner's save of the
# fixture, criteria_saved.xlsx, joins this table, criteria_saved 228 at
# no-differ, its 213 computed agreeing with Excel's, 205 to the bit and
# the variance's 8 to fifteen digits, and the 15 labelled.
# 2026-10-20, KERNEL.8's sixth slice, arrays within a formula: arrays 195,
# the fixture built by the door (scripts/recalc/arrays.txt), 192 agreeing
# with the values it wrote and 3 labelled (two spills and an array past the
# grid's limit), pinned 'built' until the owner's save of it,
# arrays_saved.xlsx, joins this table. The fixture's and the OpenDocument
# fixture's legacy array formula, E3, computes its first value and agrees,
# and the OpenDocument file's SEQUENCE, a plain formula there, its first:
# fixture 24 agreeing, opendocument 26. Four goldens' labels moved, not
# their counts: a dynamic formula's answer of many a spill, and the text
# fixture's 163 SUMPRODUCT ranks computing their comparisons, which the
# order of texts labels.
# 2026-10-21, folded to Excel's first save of it, which repaired every
# #CALC! the build cached: arrays 210, 199 agreeing and 11 unchecked, the
# 8 #CALC! answers now held with no value and Excel's save of them read
# off their rich values; 15 rows for the second save, A200 to A214.
# The text fixture's A142, TEXTJOIN past the text limit, which its save
# holds as a rich #CALC! that the reader took as its fallback #VALUE!:
# texts_saved agreeing at #CALC!, and texts built again, its A142 holding
# no value, 189 agreeing; lookups_saved's A107 read as the #SPILL! it is.
# 2026-10-21, Excel's second save, the last by the stop rule stated before
# the first: two rows differed and are folded, VLOOKUP's value sought
# forced in a legacy formula (A203) and CONCAT past the text limit #CALC!
# (A214), and the owner's save of the fixture, arrays_saved.xlsx, joins this
# table, arrays_saved 213 at no-differ, its 210 computed agreeing with
# Excel's, the legacy array formulas K1:K3 among them, and two spills and an
# array past the grid's limit labelled (the owner kept the label). arrays
# 210, its agree floor lowered by one: A214 a #CALC! answer that holds no
# value, 198 agreeing.
# 2026-10-21, KERNEL.53, a formula read by a formula: formulas 95, the
# fixture built by the door (scripts/recalc/formulas.txt), its 93 formulas
# 79 agreeing with the values it wrote and 14 labelled: nine texts Excel
# 365 may show with an @, two spans of sheets, the two cells reading their
# own formulas (two cycle rows, so 95 lines), and a function the language
# does not hold. Pinned 'built' until the owner's save of it,
# formulas_saved.xlsx, joins this table.
# 2026-10-22, folded to Excel's first save of it (every computed row
# agreeing, every @ the rule marks shown by Excel, none it does not): a span
# of sheets #VALUE!, and D1 a sum Excel shows with no @, for the second
# save's legacy array formula: formulas 95, 82 agreeing and 11 labelled.
# Excel's second save, the stop rule's last, D1 entered again with
# Ctrl+Shift+Enter: its FORMULATEXT {=SUM(C1:C3)}, the braces as built, and
# the span's fold agreeing; formulas_saved joins this table, 95 at
# no-differ, its 82 computed agreeing with Excel's and 11 labelled.
# 2026-10-30, KERNEL.60, ADDRESS: its own fixture, built by the door
# (scripts/recalc/address.txt), 538 formulas, 403 agreeing with the values it wrote and the
# rest labelled: an address in R1C1, one into another workbook, a name with a
# character beyond ASCII that is no letter, an answer past 258 characters, a
# branch of IF left out, and a text Excel shows with an @. Excel's second save
# of it, address_saved.xlsx, the stop rule's last, joins this table, 538 at
# no-differ, its 403 computed agreeing with Excel's.
# 2026-10-30, KERNEL.71, BITAND, BITOR and BITXOR: their own fixture, built by the
# door (scripts/recalc/bits.txt), 895 formulas, 893 agreeing with the values it wrote
# and the other two a text Excel shows with an @. Excel's one save of it,
# bits_saved.xlsx, joins this table, 895 at no-differ, its 893 computed agreeing with
# Excel's, no fold wanted.
# 2026-11-15, KERNEL.29, LET, LAMBDA and the functions that take a function: their
# own fixture, written by the core with its defined names, which no sentence defines
# (core/src/reflect/lambda_golden.rs, FRAZARO_BLESS=1), 85 formulas, 78 agreeing with
# the values it wrote, five a function's value or BYROW's row read as one value
# (#CALC!, which the file holds only as a rich value), one a spill and one a name
# holding no function called, labelled. 2026-11-16: Excel's save of it,
# lambda_saved.xlsx, joins this table at no-differ, 83 agreeing once three rules
# it showed were folded (a function's value read as a value #VALUE!, a cell's
# answer alone #CALC!; a MAKEARRAY count not whole #VALUE!; a defined name called
# its value called, RATEN(1) #VALUE!), the spill unchecked, and CNT(4096), 4,097
# calls deep, which Excel computes and the language answers #NUM! past its depth
# of 4,096 (the owner's decision), left out of the pin by name and held to differ,
# the measurement recorded and never chased (the stop rule). The fixture written
# again for the second save, 93 formulas, eight confirming the folds, 88 agreeing
# and four a function's value as a cell's answer, #CALC!. Excel's second save, the
# stop rule's last, in its place: 93 formulas, 90 agreeing, the eight confirming the
# folds but SPOT(1), a name holding a reference called, #REF! in Excel where the
# language answers #VALUE!, a rule a second save shows and none confirms, left out
# of the pin by name beside the recursion. The fixture written again for a third save at
# the owner's word, 104 formulas, 99 agreeing: eleven more, what the information
# functions and IFERROR make of a function, a function chosen by IF or CHOOSE and
# called, and a reference called, as a local and as a range's name. Excel's
# third save, repaired at the owner's word, in the second's place: 102 formulas, Excel
# having removed the two that call IFERROR's answer in place, 100 agreeing once two
# rules it showed were folded (the information functions read a function as a kind
# of its own; a reference called #REF!), so SPOT(1) leaves the pin's left; the spill
# unchecked and CNT(4096) left. The fixture's two IFERRORs called through a name.
#
# 2026-10-30, KERNEL.68, the information functions: info 788 lines, the fixture
# built by the door (scripts/recalc/info.txt), its 787 formulas and one cycle's
# row, 786 agreeing with what the build held; info_saved, Excel's second save, the
# same, none differing, 'ISREF(A25)' in A25 a cycle by the owner's decision of
# 2026-10-21.
# 2026-10-30, KERNEL.70, a formula read as Excel 365 reads it typed: typed_saved 58,
# Excel's save of scripts/recalc/typed.txt with each text written through
# Range.Formula2, 49 agreeing and nine answers of many labelled.
# 2026-11-18, KERNEL.55's second slice, a legacy array formula over a block computed
# once and laid into it, each cell of the block a row of its own: fixture 30 and
# opendocument 31, the reflect fixture's E4 and the OpenDocument twin's E4 and F2
# agreeing with their files, 1600 and 2; and Excel's save of the item's probe,
# spills_saved.xlsx (core/src/reflect/spills_golden.rs), joins this table at
# no-differ: 180 rows, 128 agreeing, the 59 of its blocks and the 30 of its legacy
# edges among them once two rules it showed were folded (a legacy array formula's
# HLOOKUP and VLOOKUP force the value sought and the kind; INDEX's row and column of
# a reference forced in a legacy formula and a legacy array formula alike), and 52
# a spill's or a reader's of one, labelled until the item's next slice computes them.
# 2026-11-18, KERNEL.55's third slice, a dynamic formula's spill computed and laid into
# the cells beside it, each a row of its own: spills_saved 232 rows, 219 agreeing, every
# spill of its Spills and Typed sheets computed and agreeing with the extent and the
# values Excel saved, blocked where Excel blocked it (a value, a formula, a merged range,
# the sheet's edges), the two spills meeting at K3 and what reads them labelled (the
# stop rule's), and six the language's own; typed_saved 107, every row agreeing, its
# nine extents among them; lookups_saved 166, 163 agreeing, A106:B106 spilled and A107
# #SPILL!, blocked as Excel's save holds it; intersect_saved 49, every row agreeing;
# arrays_saved 217, 216 agreeing; lambda_saved's MAP #SPILL! agreeing, 101; fixture 31,
# 27 agreeing, its SEQUENCE(2) and F2. The door's three builds holding spills, lookups,
# intersect and arrays, built again, each anchor's ref its extent and each spilled cell
# holding its value, no other row moved: lookups 166 and 162 agreeing, intersect 49 and
# 49, arrays 214 and 204; a #SPILL!, which the file holds only as a rich value, holding
# none, as #CALC! does (lookups' A107, lambda's MAP).
# 2026-11-18, KERNEL.55's fourth slice, decision 3, the writer storing each formula
# as Excel stores the same text typed (vla-lang's calc::stored, the 90 texts Excel's
# two saves typed held to it): the nine builds a formula of which moved built again,
# every formula the rule turns legacy computing what Excel's save of it read dynamic
# (131, none differing), and the rest read as typed: subset 108, every row agreeing,
# IF's range and COLUMN's spilling; intersect 49, every row agreeing, its legacy
# sheet saying SINGLE where it means the intersection, written bare as Excel saved it;
# arrays 217 and 207 and bits 915 and 905, an array a function lifts summed whole and
# spilled; formulas 95 and 82, a range blocked by its neighbors #SPILL! and FORMULATEXT
# of a dynamic formula computed; lookups, texts and address their kinds alone; and
# info 788, its agree floor lowered by 81 to 702: each IS function of an array constant,
# typed beside its neighbors, spills and is blocked, #SPILL!, which holds no value,
# its legacy reading held by info_saved, Excel's save, still.
# 2026-11-19, KERNEL.55, Excel's second save of its probe, made over the first's file
# under the stop rule, its last: spills_saved 279 rows, the first's 232 each as it
# read them and 47 new, 262 agreeing, none differing; three rules it showed folded,
# INDEX's row and column of an array forced in a legacy formula and a legacy array
# formula as a reference's are, a block's every cell holding the block's formula, and
# A1# of a block's anchor its block; and two spills whose boxes meet though their
# answers do not, AW1 and AV3, and what reads them labelled, as K1 and J3 are.
# The writer's rule corrected by the same save, the four builds it moves built again:
# lookups 166 and intersect 49 as they read, intersect's two SINGLE(INDEX(...)) of a
# reference written without it; info 788 as it read; and formulas 95, its agree floor
# lowered by one to 81: Data!A13, =INDEX(C1:C3,2), now legacy as Excel stores it typed,
# and FORMULATEXT of it, A33, labelled, a legacy INDEX being a text Excel may show
# with an @ (KERNEL.53's reading, which no save of a legacy INDEX settles).
# 2026-12-23, KERNEL.77, COS, EXP, LN, LOG, LOG10, PI, POWER and SQRT, and SIN by the
# language's own text: their own fixture, built by the door
# (scripts/recalc/elementary.txt), 1111 formulas, 1100 agreeing with the values it
# wrote, ten a spill its neighbors block, #SPILL!, which holds no value, and one a
# whole column's, which no plan bounds. This is its second form, of 2026-12-24. The
# owner's first save of it was opened by Excel's repair, which took out five formulas
# that spelled a number past 9.99999999999999E+307, the greatest Excel lets a formula
# spell, so they are written within it; of the 1001 formulas left, 981 agreed with
# Excel's values, and sixteen sines and cosines, two whole powers and POWER(-8,1/3)
# differed. 105 formulas ask that save's questions, the Functions sheet's columns K,
# L and M. The owner's second save, elementary_saved.xlsx, of the same day, joins
# this table at no-differ: every formula kept, 1082 agreeing with Excel's values,
# the ten blocked spills among them, #SPILL! in both, the whole column's unchecked,
# and 28 left by name. Its columns K and L showed Excel's rule for a negative
# number's root, one over an odd whole number to fifteen digits, which the language
# answers by since (eval.rs, odd_root): 95 of their 96 agree, and K73,
# POWER(-1E+300,1/3), is left, Excel's own power 23 doubles from the true one. The
# others left are Excel's arithmetic and no rule's: sixteen sines and cosines of an
# angle at a multiple of pi or a large one, reduced by a pi too short (H16, H21,
# H26:H30, I14, I15, I20, I25:I30); two whole powers it multiplies out (G23, G33);
# and column M, an angle of 2^27 or more, where Excel answers #NUM! and the language
# the sine and the cosine (M1:M7), and the two angles just under it (M8, M9), short
# as the sixteen are. No third save is asked for.
#
# Pin: 'agree' - every verdict agree (a host saved the file and the subset
# computes all of it); 'no-differ' - no verdict differ (a host's save that
# holds formulas outside the subset, or a script's cached values, two
# lineages agreeing); 'built' - no verdict differ and no computed value
# missing from the file (the door's own build, which folds every value it
# computes and no other). Left - the cells a fixture leaves out of its pin by
# name, each a measured difference a stop rule keeps, held to differ.
$goldens = @(
    @{ Name = 'saved';         Fixture = 'scripts/reflect/saved.xlsx';        Golden = 'scripts/recalc/saved_calc.vla';         Floor = 5;   Pin = 'agree';     AgreeFloor = 5 },
    @{ Name = 'fixture';       Fixture = 'scripts/reflect/fixture.xlsx';      Golden = 'scripts/recalc/fixture_calc.vla';       Floor = 31;  Pin = 'no-differ'; AgreeFloor = 27 },
    @{ Name = 'build_fixture'; Fixture = 'scripts/build/fixture_golden.xlsx'; Golden = 'scripts/recalc/build_fixture_calc.vla'; Floor = 5;   Pin = 'built';     AgreeFloor = 5 },
    @{ Name = 'opendocument';  Fixture = 'scripts/reflect/opendocument.ods';  Golden = 'scripts/recalc/opendocument_calc.vla';  Floor = 31;  Pin = 'no-differ'; AgreeFloor = 28 },
    @{ Name = 'subset';        Fixture = 'scripts/recalc/subset.xlsx';        Golden = 'scripts/recalc/subset_calc.vla';        Floor = 108; Pin = 'built';     AgreeFloor = 108 },
    @{ Name = 'subset_saved';  Fixture = 'scripts/recalc/subset_saved.xlsx';  Golden = 'scripts/recalc/subset_saved_calc.vla';  Floor = 106; Pin = 'no-differ'; AgreeFloor = 106 },
    @{ Name = 'edges';         Fixture = 'scripts/recalc/edges.xlsx';         Golden = 'scripts/recalc/edges_calc.vla';         Floor = 16;  Pin = 'built';     AgreeFloor = 16 },
    @{ Name = 'lookups';       Fixture = 'scripts/recalc/lookups.xlsx';       Golden = 'scripts/recalc/lookups_calc.vla';       Floor = 166; Pin = 'built';     AgreeFloor = 162 },
    @{ Name = 'lookups_saved'; Fixture = 'scripts/recalc/lookups_saved.xlsx'; Golden = 'scripts/recalc/lookups_saved_calc.vla'; Floor = 166; Pin = 'no-differ'; AgreeFloor = 163 },
    @{ Name = 'intersect';     Fixture = 'scripts/recalc/intersect.xlsx';     Golden = 'scripts/recalc/intersect_calc.vla';     Floor = 49;  Pin = 'built';     AgreeFloor = 49 },
    @{ Name = 'intersect_saved'; Fixture = 'scripts/recalc/intersect_saved.xlsx'; Golden = 'scripts/recalc/intersect_saved_calc.vla'; Floor = 49; Pin = 'no-differ'; AgreeFloor = 49 },
    @{ Name = 'texts';         Fixture = 'scripts/recalc/texts.xlsx';         Golden = 'scripts/recalc/texts_calc.vla';         Floor = 357; Pin = 'built';     AgreeFloor = 189 },
    @{ Name = 'texts_saved';   Fixture = 'scripts/recalc/texts_saved.xlsx';   Golden = 'scripts/recalc/texts_saved_calc.vla';   Floor = 357; Pin = 'no-differ'; AgreeFloor = 190 },
    @{ Name = 'dates';         Fixture = 'scripts/recalc/dates.xlsx';         Golden = 'scripts/recalc/dates_calc.vla';         Floor = 1377; Pin = 'built';    AgreeFloor = 1329 },
    @{ Name = 'dates_saved';   Fixture = 'scripts/recalc/dates_saved.xlsx';   Golden = 'scripts/recalc/dates_saved_calc.vla';   Floor = 1377; Pin = 'no-differ'; AgreeFloor = 1329 },
    @{ Name = 'criteria';      Fixture = 'scripts/recalc/criteria.xlsx';      Golden = 'scripts/recalc/criteria_calc.vla';      Floor = 228;  Pin = 'built';    AgreeFloor = 225 },
    @{ Name = 'criteria_saved'; Fixture = 'scripts/recalc/criteria_saved.xlsx'; Golden = 'scripts/recalc/criteria_saved_calc.vla'; Floor = 228;  Pin = 'no-differ'; AgreeFloor = 213 },
    @{ Name = 'arrays';        Fixture = 'scripts/recalc/arrays.xlsx';        Golden = 'scripts/recalc/arrays_calc.vla';        Floor = 217;  Pin = 'built';    AgreeFloor = 207 },
    @{ Name = 'arrays_saved';  Fixture = 'scripts/recalc/arrays_saved.xlsx';  Golden = 'scripts/recalc/arrays_saved_calc.vla';  Floor = 217;  Pin = 'no-differ'; AgreeFloor = 216 },
    @{ Name = 'formulas';      Fixture = 'scripts/recalc/formulas.xlsx';      Golden = 'scripts/recalc/formulas_calc.vla';      Floor = 95;   Pin = 'built';    AgreeFloor = 81 },
    @{ Name = 'formulas_saved'; Fixture = 'scripts/recalc/formulas_saved.xlsx'; Golden = 'scripts/recalc/formulas_saved_calc.vla'; Floor = 95;  Pin = 'no-differ'; AgreeFloor = 82 },
    @{ Name = 'address';       Fixture = 'scripts/recalc/address.xlsx';       Golden = 'scripts/recalc/address_calc.vla';       Floor = 538;  Pin = 'built';     AgreeFloor = 403 },
    @{ Name = 'address_saved'; Fixture = 'scripts/recalc/address_saved.xlsx'; Golden = 'scripts/recalc/address_saved_calc.vla'; Floor = 538;  Pin = 'no-differ'; AgreeFloor = 403 },
    @{ Name = 'info';          Fixture = 'scripts/recalc/info.xlsx';          Golden = 'scripts/recalc/info_calc.vla';          Floor = 788;  Pin = 'built';    AgreeFloor = 702 },
    @{ Name = 'info_saved';    Fixture = 'scripts/recalc/info_saved.xlsx';    Golden = 'scripts/recalc/info_saved_calc.vla';    Floor = 788;  Pin = 'no-differ'; AgreeFloor = 786 },
    @{ Name = 'typed_saved';   Fixture = 'scripts/recalc/typed_saved.xlsx';   Golden = 'scripts/recalc/typed_saved_calc.vla';   Floor = 107;   Pin = 'no-differ'; AgreeFloor = 107 },
    @{ Name = 'bits';          Fixture = 'scripts/recalc/bits.xlsx';          Golden = 'scripts/recalc/bits_calc.vla';          Floor = 915;  Pin = 'built';     AgreeFloor = 905 },
    @{ Name = 'bits_saved';    Fixture = 'scripts/recalc/bits_saved.xlsx';    Golden = 'scripts/recalc/bits_saved_calc.vla';    Floor = 895;  Pin = 'no-differ'; AgreeFloor = 893 },
    @{ Name = 'lambda';        Fixture = 'scripts/recalc/lambda.xlsx';        Golden = 'scripts/recalc/lambda_calc.vla';        Floor = 104;  Pin = 'built';     AgreeFloor = 99 },
    @{ Name = 'lambda_saved';  Fixture = 'scripts/recalc/lambda_saved.xlsx';  Golden = 'scripts/recalc/lambda_saved_calc.vla';  Floor = 102;  Pin = 'no-differ'; AgreeFloor = 101; Left = @('Functions!A57') },
    @{ Name = 'spills_saved';  Fixture = 'scripts/recalc/spills_saved.xlsx';  Golden = 'scripts/recalc/spills_saved_calc.vla';  Floor = 279;  Pin = 'no-differ'; AgreeFloor = 262 },
    @{ Name = 'elementary';    Fixture = 'scripts/recalc/elementary.xlsx';    Golden = 'scripts/recalc/elementary_calc.vla';    Floor = 1111; Pin = 'built';     AgreeFloor = 1100 },
    @{ Name = 'elementary_saved'; Fixture = 'scripts/recalc/elementary_saved.xlsx'; Golden = 'scripts/recalc/elementary_saved_calc.vla'; Floor = 1111; Pin = 'no-differ'; AgreeFloor = 1082; Left = @(
        'functions!G23', 'functions!G33', 'functions!K73',
        'functions!H16', 'functions!H21', 'functions!H26', 'functions!H27', 'functions!H28', 'functions!H29', 'functions!H30',
        'functions!I14', 'functions!I15', 'functions!I20', 'functions!I25', 'functions!I26', 'functions!I27', 'functions!I28', 'functions!I29', 'functions!I30',
        'functions!M1', 'functions!M2', 'functions!M3', 'functions!M4', 'functions!M5', 'functions!M6', 'functions!M7', 'functions!M8', 'functions!M9') }
)

# --- the study's workbooks: agreement alone, no golden stored -----------------
# 2026-10-08, KERNEL.7: find_a and find_b 80 formulas each, build_a and
# build_b 8 each, every one agreeing with the cached value
# tools/build_study_fixture.ps1 computed; differ is pinned at 0.
$agreements = @(
    @{ Name = 'find_a';  Fixture = 'scripts/study/find_a.xlsx';  Agree = 80 },
    @{ Name = 'find_b';  Fixture = 'scripts/study/find_b.xlsx';  Agree = 80 },
    @{ Name = 'build_a'; Fixture = 'scripts/study/build_a.xlsx'; Agree = 8 },
    @{ Name = 'build_b'; Fixture = 'scripts/study/build_b.xlsx'; Agree = 8 }
)
# The study folder is KERNEL.3's; until it is committed the agreement is
# skipped, never failed, so this check stands on its own fixtures alone.
$studyPresent = Test-Path (Join-Path $repoRoot 'scripts/study')

# A text as its lines: line endings normalized, trailing blank lines dropped.
function Get-Lines([string]$text) {
    $t = $text -replace "`r`n", "`n"
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($l in ($t -split "`n")) { $lines.Add($l) }
    while ($lines.Count -gt 0 -and $lines[$lines.Count - 1] -eq '') { $lines.RemoveAt($lines.Count - 1) }
    return ,$lines
}

# The relation a line is a row of, or '' when the line is not a row.
function Get-Relation([string]$line) {
    $m = [regex]::Match($line, '^\(([a-z]+) ')
    if (-not $m.Success) { return '' }
    return $m.Groups[1].Value
}

# The quoted strings of a form, in order, unescaped as WriteDatum escapes.
function Get-Strings([string]$line) {
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($m in [regex]::Matches($line, '"((?:[^"\\]|\\.)*)"')) { $out.Add(($m.Groups[1].Value -replace '\\(.)', '$1')) }
    return ,$out
}

# An A1 address as (row, column), or $null.
function Get-RowCol([string]$addr) {
    $m = [regex]::Match($addr, '^([A-Z]+)([0-9]+)$')
    if (-not $m.Success) { return $null }
    $col = 0
    foreach ($ch in $m.Groups[1].Value.ToCharArray()) { $col = $col * 26 + ([int][char]$ch - [int][char]'A' + 1) }
    return @([int]$m.Groups[2].Value, $col)
}

# A calc row's six fields, read off the line after its three quoted strings:
# the computed datum, the cached datum and the verdict, or $null when the
# line is not shaped as a calc row.
function Get-CalcFields([string]$line) {
    $m = [regex]::Match($line, '^\(calc "(?:[^"\\]|\\.)*" "(?:[^"\\]|\\.)*" "(?:[^"\\]|\\.)*" (.*) (agree|differ|unchecked)\)$')
    if (-not $m.Success) { return $null }
    $rest = $m.Groups[1].Value
    $cached = ''
    if ($rest -match ' none$') { $cached = 'none'; $computed = $rest.Substring(0, $rest.Length - 5) }
    elseif ($rest -match ' (\(error "[^"]*"\)|\(date "[^"]*"\)|"(?:[^"\\]|\\.)*"|true|false|-?[0-9][0-9.eE+-]*)$') {
        $cached = $Matches[1]; $computed = $rest.Substring(0, $rest.Length - $cached.Length - 1)
    } else { return $null }
    return @{ Computed = $computed; Cached = $cached; Verdict = $m.Groups[2].Value }
}

# The fixed order and the row shapes, read off a golden's lines, and the
# counts of each verdict: problems (empty when they hold) and the counts.
# $left names the cells (Sheet!A1) a fixture leaves out of its pin, each a
# measured difference the stop rule keeps (KERNEL.29): counted apart, each
# held to differ, so that a change on either side is seen.
function Test-Order($lines, $left) {
    $problems = New-Object System.Collections.Generic.List[string]
    $counts = @{ agree = 0; differ = 0; unchecked = 0; cycles = 0; rows = 0; bare = 0; left = 0 }
    $leftNames = if ($null -eq $left) { @() } else { $left }
    $leftSeen = @{}
    $inCalc = $false
    $sheet = $null
    $seenSheets = @{}
    $lastCell = $null
    $n = 0
    foreach ($line in $lines) {
        $n++
        $rel = Get-Relation $line
        if ($rel -eq 'cycle') {
            if ($inCalc) { $problems.Add("line ${n}: a cycle row after the calc rows began: $line") }
            $counts.cycles++
            if ((Get-Strings $line).Count -lt 1) { $problems.Add("line ${n}: a cycle row naming no cell: $line") }
            continue
        }
        if ($rel -ne 'calc') { $problems.Add("line ${n}: not a row of the calc record: $line"); continue }
        $inCalc = $true
        $counts.rows++
        $strings = Get-Strings $line
        if ($strings.Count -lt 3) { $problems.Add("line ${n}: a calc row short of its sheet, address and formula: $line"); continue }
        if (-not $strings[2].StartsWith('=')) { $problems.Add("line ${n}: the formula does not begin with =: $line") }
        $f = Get-CalcFields $line
        if ($null -eq $f) { $problems.Add("line ${n}: not shaped as a calc row (computed, cached, verdict): $line"); continue }
        $at = "$($strings[0])!$($strings[1])"
        if ($leftNames -contains $at) {
            $leftSeen[$at] = $true
            $counts.left++
            if ($f.Verdict -ne 'differ') { $problems.Add("line ${n}: $at is left out of the pin as a measured difference, but its verdict is $($f.Verdict): $line") }
        } else {
            $counts[$f.Verdict]++
        }
        $notComputed = $f.Computed.StartsWith('(not-computed ')
        # A computed value the file holds nothing for, but a #CALC! answer,
        # which the build writes with no value (KERNEL.8, slice f).
        # `#CALC!` and `#SPILL!` (KERNEL.55) have no cell error value: the
        # writer caches neither, as Excel saves each as a rich value.
        $unheld = $f.Computed -eq '(error "#CALC!")' -or $f.Computed -eq '(error "#SPILL!")'
        if (-not $notComputed -and $f.Cached -eq 'none' -and -not $unheld) { $counts.bare++ }
        if ($f.Verdict -ne 'unchecked' -and ($notComputed -or $f.Cached -eq 'none')) { $problems.Add("line ${n}: a verdict of $($f.Verdict) with nothing to compare: $line") }
        if ($f.Verdict -eq 'unchecked' -and -not $notComputed -and $f.Cached -ne 'none' -and -not $f.Cached.StartsWith('(date ')) { $problems.Add("line ${n}: unchecked though both values are there: $line") }
        if ($strings[0] -ne $sheet) {
            if ($seenSheets.ContainsKey($strings[0])) { $problems.Add("line ${n}: the sheet's rows are not together: $line") }
            $seenSheets[$strings[0]] = $true
            $sheet = $strings[0]; $lastCell = $null
        }
        $rc = Get-RowCol $strings[1]
        if ($null -eq $rc) { $problems.Add("line ${n}: not an address: $line") }
        elseif ($null -ne $lastCell -and ($rc[0] -lt $lastCell[0] -or ($rc[0] -eq $lastCell[0] -and $rc[1] -le $lastCell[1]))) { $problems.Add("line ${n}: a cell out of row-major order: $line") }
        $lastCell = $rc
    }
    foreach ($a in $leftNames) {
        if (-not $leftSeen.ContainsKey($a)) { $problems.Add("$a is left out of the pin by name, but no calc row is its") }
    }
    return @{ Problems = $problems; Counts = $counts }
}

# The pin a fixture earns, against the counts read off its golden.
function Test-Pin($g, $counts) {
    $problems = New-Object System.Collections.Generic.List[string]
    switch ($g.Pin) {
        'agree'     { if ($counts.rows -ne $counts.agree) { $problems.Add("$($g.Name): a host saved this fixture, so every row must agree; $($counts.agree) of $($counts.rows) do") } }
        'no-differ' { if ($counts.differ -ne 0) { $problems.Add("$($g.Name): $($counts.differ) row(s) differ from the cached values") } }
        'built'     { if ($counts.differ -ne 0 -or $counts.bare -ne 0) { $problems.Add("$($g.Name): the door's own build holds the value of every formula it computes, so no row may differ and none may hold nothing; $($counts.differ) differ and $($counts.bare) hold nothing") } }
    }
    if ($counts.agree -lt $g.AgreeFloor) { $problems.Add("$($g.Name): $($counts.agree) agree rows, below the floor of $($g.AgreeFloor)") }
    return ,$problems
}

# `<impl> <args>` with the door's stderr set aside: its exit code and every
# line of its stdout, read as the UTF-8 the door writes whatever the
# console's code page (KERNEL.8, slice c: the texts' fixture holds text
# beyond ASCII, which PowerShell would otherwise read by the console's).
function Invoke-Door([string]$impl, [string[]]$doorArgs) {
    $old = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    $encoding = $null
    try { $encoding = [Console]::OutputEncoding; [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }
    try {
        $global:LASTEXITCODE = 0
        $lines = & $impl @doorArgs 2>$null
        $code = $LASTEXITCODE
    } finally {
        $ErrorActionPreference = $old
        if ($null -ne $encoding) { try { [Console]::OutputEncoding = $encoding } catch { } }
    }
    if ($null -eq $code) { $code = 0 }
    $text = if ($null -eq $lines) { '' } else { (@($lines) | ForEach-Object { [string]$_ }) -join "`n" }
    return @{ ExitCode = [int]$code; Text = $text }
}

# One implementation against one golden: a list of problems, empty when its
# rows are the golden whole.
function Measure-Impl([string]$impl, $g) {
    $problems = New-Object System.Collections.Generic.List[string]
    $golden = Join-Path $repoRoot $g.Golden
    $fixture = Join-Path $repoRoot $g.Fixture
    if (-not (Test-Path $fixture)) { $problems.Add("$($g.Name): no fixture at $fixture"); return ,$problems }
    $r = Invoke-Door $impl @('calc', $fixture)
    if ($r.ExitCode -eq 3) { $problems.Add("$($g.Name): calc not attempted (exit 3), but the golden exists"); return ,$problems }
    if ($r.ExitCode -ne 0) { $problems.Add("$($g.Name): calc exited $($r.ExitCode)"); return ,$problems }
    $want = Get-Lines ([System.IO.File]::ReadAllText($golden))
    $got = Get-Lines $r.Text
    $n = [Math]::Min($want.Count, $got.Count)
    for ($i = 0; $i -lt $n; $i++) {
        if ($want[$i] -ne $got[$i]) {
            $problems.Add("$($g.Name): differs at line $($i + 1) of $($want.Count): golden $($want[$i]) / door $($got[$i])")
            return ,$problems
        }
    }
    if ($want.Count -ne $got.Count) { $problems.Add("$($g.Name): the door printed $($got.Count) lines, the golden holds $($want.Count); they agree to line $n") }
    return ,$problems
}

# One implementation against one study workbook's agreement: problems, and
# the counts line it printed.
function Measure-Agreement([string]$impl, $a) {
    $problems = New-Object System.Collections.Generic.List[string]
    $fixture = Join-Path $repoRoot $a.Fixture
    if (-not (Test-Path $fixture)) { $problems.Add("$($a.Name): no workbook at $fixture"); return @{ Problems = $problems; Line = '' } }
    $r = Invoke-Door $impl @('calc', $fixture, '--counts')
    if ($r.ExitCode -ne 0) { $problems.Add("$($a.Name): calc --counts exited $($r.ExitCode)"); return @{ Problems = $problems; Line = $r.Text } }
    $m = [regex]::Match($r.Text, 'agree (\d+) differ (\d+)')
    if (-not $m.Success) { $problems.Add("$($a.Name): no agree and differ counts in: $($r.Text)"); return @{ Problems = $problems; Line = $r.Text } }
    $agree = [int]$m.Groups[1].Value; $differ = [int]$m.Groups[2].Value
    if ($agree -lt $a.Agree) { $problems.Add("$($a.Name): $agree agree, below the floor of $($a.Agree)") }
    if ($differ -ne 0) { $problems.Add("$($a.Name): $differ row(s) differ from the cached values the builder computed") }
    return @{ Problems = $problems; Line = $r.Text }
}

# Every golden's floor, order and pin: problems, and lines to print.
function Test-Goldens() {
    $problems = New-Object System.Collections.Generic.List[string]
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($g in $goldens) {
        $path = Join-Path $repoRoot $g.Golden
        if (-not (Test-Path $path)) { $problems.Add("$($g.Name): no golden at $path"); continue }
        $rows = Get-Lines ([System.IO.File]::ReadAllText($path))
        if ($rows.Count -lt $g.Floor) {
            $problems.Add("$($g.Name): the golden holds $($rows.Count) lines, below its floor of $($g.Floor)")
            $lines.Add("  $($g.Name): $($rows.Count) lines, BELOW THE FLOOR of $($g.Floor)  FAIL")
        } elseif ($rows.Count -gt $g.Floor) {
            $lines.Add("  $($g.Name): $($rows.Count) lines, above the floor of $($g.Floor) - raise the floor in this file")
        } else {
            $lines.Add("  $($g.Name): $($g.Floor) lines, at its floor")
        }
        $order = Test-Order $rows $g.Left
        foreach ($p in $order.Problems) { $problems.Add("$($g.Name): $p"); $lines.Add("  $($g.Name): $p  FAIL") }
        $c = $order.Counts
        $leftNote = if ($c.left -gt 0) { " left $($c.left)" } else { '' }
        if ($order.Problems.Count -eq 0) { $lines.Add("  $($g.Name): the fixed order holds; $($c.cycles) cycle(s), $($c.rows) calc rows: agree $($c.agree) differ $($c.differ) unchecked $($c.unchecked)$leftNote") }
        $pin = Test-Pin $g $c
        foreach ($p in $pin) { $problems.Add($p); $lines.Add("  $p  FAIL") }
        if ($pin.Count -eq 0) { $lines.Add("  $($g.Name): the pin holds ($($g.Pin); agree floor $($g.AgreeFloor))") }
    }
    return @{ Problems = $problems; Lines = $lines }
}

if ($Control) {
    $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('frazaro_recalc_golden_' + [System.IO.Path]::GetRandomFileName())
    New-Item -ItemType Directory -Path $tmp | Out-Null
    try {
        # Both fakes answer `calc <fixture>` with the golden of the fixture's
        # base name, and `calc <fixture> --counts` with the agreement floor.
        $map = ($goldens | ForEach-Object { "'" + [System.IO.Path]::GetFileNameWithoutExtension($_.Fixture) + "' { '" + ((Join-Path $repoRoot $_.Golden) -replace "'", "''") + "' }" }) -join '; '
        $agreeMap = ($agreements | ForEach-Object { "'" + $_.Name + "' { " + $_.Agree + " }" }) -join '; '
        $common = "param([Parameter(ValueFromRemainingArguments=`$true)][string[]]`$a)`n" +
                  "`$base = [System.IO.Path]::GetFileNameWithoutExtension(`$a[1])`n" +
                  "if (`$a -contains '--counts') { `$agree = switch (`$base) { $agreeMap; default { 0 } }; `$differ = @@D@@; Write-Output `"calc: formulas `$agree computed `$agree not-computed 0 cycles 0 agree `$agree differ `$differ unchecked 0 read 0.0 ms calc 0.0 ms`"; exit 0 }`n" +
                  "`$which = switch (`$base) { $map; default { exit 3 } }`n" +
                  "`$lines = [System.IO.File]::ReadAllText(`$which) -replace `"`r`n`", `"`n`" -split `"`n`"`n"
        $fake = Join-Path $tmp 'fake.ps1'
        [System.IO.File]::WriteAllText($fake, ($common -replace "@@D@@", "0") + "`$lines | ForEach-Object { Write-Output `$_ }`nexit 0`n")
        # The mutant changes one value in the first calc row it prints, and
        # reports one differ in its counts.
        $mut = Join-Path $tmp 'mutant.ps1'
        $flip = "for (`$i = 0; `$i -lt `$lines.Count; `$i++) { if (`$lines[`$i] -like '(calc *') { `$lines[`$i] = `$lines[`$i] -replace ' (agree|differ|unchecked)\)`$', ' X `$1)'; break } }`n"
        [System.IO.File]::WriteAllText($mut, ($common -replace "@@D@@", "1") + $flip + "`$lines | ForEach-Object { Write-Output `$_ }`nexit 0`n")
        $fakeProblems = 0; $mutantProblems = 0; $named = $true
        foreach ($g in $goldens) {
            $r1 = Measure-Impl $fake $g
            $r2 = Measure-Impl $mut $g
            $fakeProblems += $r1.Count; $mutantProblems += $r2.Count
            $rows = Get-Lines ([System.IO.File]::ReadAllText((Join-Path $repoRoot $g.Golden)))
            $firstCalc = 0
            for ($i = 0; $i -lt $rows.Count; $i++) { if ($rows[$i] -like '(calc *') { $firstCalc = $i + 1; break } }
            if ($r2.Count -ne 1 -or -not ($r2[0] -like "*differs at line $firstCalc of*")) { $named = $false }
            Write-Output ("control, {0}: the fake has {1} problem(s); the mutant {2}: {3}" -f $g.Name, $r1.Count, $r2.Count, ($r2 -join '; '))
        }
        $fakeAgree = 0; $mutantAgree = 0
        if ($studyPresent) {
            foreach ($a in $agreements) {
                $m1 = Measure-Agreement $fake $a
                $m2 = Measure-Agreement $mut $a
                $fakeAgree += $m1.Problems.Count; $mutantAgree += $m2.Problems.Count
                Write-Output ("control, {0}: the fake's agreement has {1} problem(s); the mutant's {2}" -f $a.Name, $m1.Problems.Count, $m2.Problems.Count)
            }
        } else {
            $mutantAgree = $agreements.Count
            Write-Output 'control: the study folder is not in this tree; the agreement cases are skipped'
        }
        # The pins: the saved golden as it is; a copy with one agree turned
        # to differ; a copy with a cycle row appended after the calc rows.
        $rows = Get-Lines ([System.IO.File]::ReadAllText((Join-Path $repoRoot $goldens[0].Golden)))
        $o0 = Test-Order $rows
        $p0 = Test-Pin $goldens[0] $o0.Counts
        $flipped = New-Object System.Collections.Generic.List[string]
        $done = $false
        foreach ($l in $rows) { if (-not $done -and $l -like '* agree)') { $flipped.Add(($l -replace ' agree\)$', ' differ)')); $done = $true } else { $flipped.Add($l) } }
        $o1 = Test-Order $flipped
        $p1 = Test-Pin $goldens[0] $o1.Counts
        $late = New-Object System.Collections.Generic.List[string]
        foreach ($l in $rows) { $late.Add($l) }
        $late.Add('(cycle "Output!B3" "Output!C2")')
        $o2 = Test-Order $late
        Write-Output ("control: the saved golden's order {0} and pin {1} problem(s); one agree turned to differ: order {2}, pin {3}: {4}; a cycle row after the calc rows: order {5}: {6}" -f $o0.Problems.Count, $p0.Count, $o1.Problems.Count, $p1.Count, ($p1 -join '; '), $o2.Problems.Count, ($o2.Problems -join '; '))
        # The built pin: the build golden as it is; a copy whose first agreeing
        # row's value the file does not hold, judged by the pin alone (its agree
        # floor set aside, which would catch it too).
        $bg = $goldens | Where-Object { $_.Name -eq 'build_fixture' }
        $brows = Get-Lines ([System.IO.File]::ReadAllText((Join-Path $repoRoot $bg.Golden)))
        $o3 = Test-Order $brows
        $p3 = Test-Pin $bg $o3.Counts
        $missed = New-Object System.Collections.Generic.List[string]
        $done = $false
        foreach ($l in $brows) {
            $f = Get-CalcFields $l
            if (-not $done -and $null -ne $f -and $f.Verdict -eq 'agree') {
                $missed.Add($l.Substring(0, $l.Length - (' ' + $f.Cached + ' agree)').Length) + ' none unchecked)'); $done = $true
            } else { $missed.Add($l) }
        }
        $o4 = Test-Order $missed
        $p4 = Test-Pin @{ Name = $bg.Name; Pin = $bg.Pin; AgreeFloor = 0 } $o4.Counts
        Write-Output ("control: the build golden's order {0} and pin {1} problem(s); one computed value the file does not hold: order {2}, pin {3}: {4}" -f $o3.Problems.Count, $p3.Count, $o4.Problems.Count, $p4.Count, ($p4 -join '; '))
        if ($fakeProblems -eq 0 -and $named -and $mutantProblems -eq $goldens.Count -and $fakeAgree -eq 0 -and $mutantAgree -eq $agreements.Count -and $o0.Problems.Count -eq 0 -and $p0.Count -eq 0 -and $o1.Problems.Count -eq 0 -and $p1.Count -ge 1 -and $o2.Problems.Count -ge 1 -and $done -and $o3.Problems.Count -eq 0 -and $p3.Count -eq 0 -and $o4.Problems.Count -eq 0 -and $p4.Count -ge 1) {
            Write-Output 'OK: the check passes every golden and every agreement, fails the mutant on each naming its line, fails a differ where every row must agree, catches a cycle row out of order, and fails a build that does not hold a value it computed'
            exit 0
        }
        Write-Output 'FAIL: the control did not behave as the header says'
        exit 1
    } finally {
        Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
    }
}

Write-Output '=== THE RECALC GOLDENS: REPRODUCED WHOLE, NEVER SHORTER, IN THE FIXED ORDER, EVERY SAVED VALUE AGREEING (KERNEL.7, oracle 12) ==='
$failed = New-Object System.Collections.Generic.List[string]
$tg = Test-Goldens
$tg.Lines | ForEach-Object { Write-Output $_ }
foreach ($p in $tg.Problems) { $failed.Add($p) }

# --- the door ---------------------------------------------------------------
$door = $Impl
if ($door -eq '') {
    foreach ($candidate in @('target/debug/frazaro.exe', 'target/release/frazaro.exe', 'target/debug/frazaro', 'target/release/frazaro')) {
        $p = Join-Path $repoRoot $candidate
        if (Test-Path $p) { $door = $p; break }
    }
}
if ($door -eq '') {
    Write-Output '  SKIPPED: no door built (target/debug/frazaro.exe) and no -Impl given; the floors, the order and the pins were checked'
} else {
    if (-not [System.IO.Path]::IsPathRooted($door)) { $door = Join-Path (Get-Location) $door }
    Write-Output "  door: $door"
    foreach ($g in $goldens) {
        $r = Measure-Impl $door $g
        if ($r.Count -eq 0) { Write-Output "  $($g.Name): the door reproduces the golden whole" }
        foreach ($p in $r) { $failed.Add($p); Write-Output "  $p  FAIL" }
    }
    if ($studyPresent) {
        foreach ($a in $agreements) {
            $m = Measure-Agreement $door $a
            if ($m.Problems.Count -eq 0) { Write-Output "  $($a.Name): agrees ($($m.Line -replace '^calc: ', '' -replace ' read .*$', ''))" }
            foreach ($p in $m.Problems) { $failed.Add($p); Write-Output "  $p  FAIL" }
        }
    } else {
        Write-Output '  SKIPPED: the study workbooks (scripts/study/, KERNEL.3) are not in this tree; their agreement is held where they are'
    }
}

if ($failed.Count -gt 0) {
    Write-Output ''
    Write-Output "FAIL: $($failed.Count) problem(s)"
    $failed | ForEach-Object { Write-Output "  - $_" }
    exit 1
}
Write-Output 'OK: every recalc golden at or above its floor, in the fixed order, its pin holding, reproduced whole by the door where one is built, and the study''s workbooks agreeing'
exit 0
