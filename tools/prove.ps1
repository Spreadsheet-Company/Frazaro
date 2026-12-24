<#
prove.ps1 - the conformance harness: PORT.4's runner, slice 0 of
docs/HORIZON.md section 12. The treaty it enforces is conformance/README.md.

WHY: the VBA in src/ is the reference implementation (SD-18) and cannot run
outside Excel, so it testifies through the goldens it produced. Any other
implementation of the language is held to those goldens, the phrasebook proofs
and the engine proofs by this one runner, so that "the port matches" is a
number someone can quote and not a feeling.

THREE MODES:
  (default)   inventory: list every oracle with its count or size.
  -Impl <p>   score the implementation at <p> (an .exe or a .ps1; see the
              contract in conformance/README.md) against every oracle.
  -Control    prove the runner itself: a fake implementation that answers
              from the goldens must pass, and a mutant with one byte changed
              and one proof failed must fail. run_checks.ps1 -WithExtras runs
              this mode.

NOT NAMED check_*.ps1, deliberately: it takes arguments and has modes, so it
belongs with the other verifiers run_checks.ps1 lists by hand, not with the
plain pass/fail scans. House style otherwise: PowerShell 5.1, host-free, no
Excel, no COM, no network.

Usage:
  powershell -File tools\prove.ps1
  powershell -File tools\prove.ps1 -Impl C:\path\to\frazaro.exe
  powershell -File tools\prove.ps1 -Impl C:\path\to\wrapper.ps1 -ShowAll
  powershell -File tools\prove.ps1 -Control
Exit code: 0 when every attempted oracle passed (or, in inventory mode, when
every oracle file exists); 1 otherwise.

2026-10-01, PORT.5 (the treaty's amendment of that date): a fourth kind,
compile - the .vla golden, less its GENERATED stamp line, with prelude.vla,
to the .vba golden. The runner writes the stamp-less program to a file in a
scratch directory and names it in the result, so what was compiled is a file
someone can read; the control's fake answers it from the .vba golden and the
mutant changes one byte, as for the translate kinds.

2026-10-02, PORT.6 (the treaty's amendment of that date): oracle 1's .vla
golden begins with the same writer's stamp line, which the runner drops
before comparing, as it does for compile. Oracle 3's count, n, is the number
of test-success and test-fail forms the loader runs after a phrasebook's own
generators have expanded: read from the <name>_expanded.vla export beside the
source when there is one (its source-hash stamp checked against the source,
so a stale export fails here rather than counting), and from the source's
own top-level forms otherwise. The control's fake counts the same way.

2026-10-02, LX.15 (the treaty's third amendment of that date): a file under
scripts/polyglotta/ that holds no <lingua>-vla rule and no proof form is a
library of macros a program includes (alien.vla), not a phrasebook. It is
inventoried as a library and never scored; the control's attempted count
leaves it out.

2026-10-03, PORT.7 (the treaty's amendment of that date): a fifth kind,
build - scripts/build/fixture.txt, with prelude.vla and english.vla, to
scripts/build/fixture_golden.xlsx, a workbook, compared byte for byte with
no normalization, since a zip is bytes. The implementation writes the file
at --out in the runner's scratch directory, which the result names; the
control's fake copies the golden there and the mutant changes one byte of
it. The golden is the core's own, opened by the owner in Excel (the
amendment says why), not one the VBA reference produced.

2026-10-03, PORT.8 (the treaty's amendment of that date, slice 8a): a sixth
kind, reflect - a fixture workbook to its expected relations, one form a
line in a fixed order, compared as text the way the translate kinds compare
it. Four rows: the reader's own fixture (scripts/reflect/fixture.xlsx, which
tools/build_reflect_fixture.ps1 writes), the two build goldens read back,
and the model the into golden was built into; each golden is the core's own
output, blessed by the owner reading the fixture in Excel by eye. The
control's fake answers each from the golden beside its fixture and the
mutant changes one character.

2026-10-04, PORT.8 (the treaty's amendment of that date, slice 8c): a
seventh kind, diff - two fixture workbooks to their difference, one form a
line in a fixed order, compared as text the way the reflect kind compares
it. Three rows: the first build golden against its Excel-saved copy, the
model against the into golden built into it, and the reader's fixture
against the changed copy build_reflect_fixture.ps1 -Changed writes; the
changed copy is also the reflect kind's sixth row. The control's fake
answers each from the golden of the pair, found by the new file's name,
and the mutant changes one character.

2026-10-05, PORT.8 (the treaty's amendment of that date, slice 8d): an
eighth kind, audit - a fixture workbook to its findings, one form a line
in a fixed order, compared as text the way the reflect kind compares it.
Three rows: the reader's fixture, its changed copy and the first build
golden. The control's fake answers each from the golden beside its
fixture; the mutant changes one character, and for a golden shorter than
the usual cut it appends one, so that a three-line golden still fails it.

2026-10-05, PORT.8 (slice 8e): the reader's OpenDocument twin of its
fixture, scripts/reflect/opendocument.ods (build_reflect_ods_fixture.ps1),
joins the reflect kind as a seventh row, the diff kind as a fourth pair
(against the .xlsx fixture: the format gap itself) and the audit kind as
a fourth row; the fakes find each golden by the fixture's name as before.

2026-10-07, KERNEL.4 (the treaty's amendment of that date): a ninth kind,
view - a fixture program, a sheet and a window to the view record, one
form a line in a fixed order, compared as text the way the reflect kind
compares it; the corpus prelude and english.vla are named, as the build
kind names them, since the record is drawn from the program's build in
memory. Six rows over the two build fixtures (scripts/view/). The
control's fake answers each from the golden of the window, found by the
program's name, the sheet and the window, and the mutant changes one
character.

2026-10-07, KERNEL.2 (the treaty's amendment of that date): a tenth kind,
distro - a distro folder (distros/<name>/, its distro.vla naming the
prelude, the base phrasebook, an overlay and the dialects by reference)
proved whole by `prove <folder>`: the base alone, then the overlay and
each dialect over the base, as the doors load them; n is the sum of the
proof forms over the books the manifest names, each counted as the prove
kind counts a file (so a book named twice counts twice, as the door proves
it twice), and the last line must be PASS n/n. Two rows, english and
espanol. The control's fake reads the manifest and answers PASS per book
and in total; the mutant answers FAIL.

2026-10-08, KERNEL.7 (the treaty's amendment of that date): an eleventh
kind, calc - a fixture workbook to its recalculation, one calc row per
formula cell with the computed value, the host's cached value and the
verdict, every cycle named first, compared as text the way the reflect
kind compares it. Seven rows: the Excel-saved fixture (scripts/reflect/
saved.xlsx, every row agree), the reader's fixture and its OpenDocument
twin, the core's own build golden, the subset's fixture
(scripts/recalc/subset.xlsx), the owner's Excel save of it
(subset_saved.xlsx, every computed row agreeing) and the edges fixture
(edges.xlsx). The control's fake answers each from the golden beside the
fixture by the fixture's name; the mutant changes one character.
2026-10-18, KERNEL.8's first slice: an eighth calc row, the lookups'
fixture (scripts/recalc/lookups.xlsx, built by the door).
2026-10-19, KERNEL.8's first slice: a ninth, the owner's Excel save of it
(lookups_saved.xlsx, no row differing). KERNEL.8's second slice: a tenth,
implicit intersection's fixture (scripts/recalc/intersect.xlsx), and an
eleventh, the owner's Excel save of it (intersect_saved.xlsx, no row
differing). KERNEL.8's third slice: a twelfth, the text functions' fixture
(scripts/recalc/texts.xlsx), and a thirteenth, the owner's Excel save of
it (texts_saved.xlsx, no row differing). KERNEL.8's fourth slice: a
fourteenth, the date functions' fixture (scripts/recalc/dates.xlsx), and a
fifteenth, the owner's fourth Excel save of it (dates_saved.xlsx, no row
differing). KERNEL.8's fifth slice: a sixteenth, the aggregates by
criteria's fixture (scripts/recalc/criteria.xlsx), and a seventeenth, the
owner's second Excel save of it (criteria_saved.xlsx, no row differing).
KERNEL.8's sixth slice: an eighteenth, the arrays' fixture
(scripts/recalc/arrays.xlsx), and a nineteenth, the owner's second Excel
save of it (arrays_saved.xlsx, no row differing). KERNEL.53: a twentieth,
the formulas read by a formula's fixture (scripts/recalc/formulas.xlsx),
and a twenty-first, the owner's second Excel save of it
(formulas_saved.xlsx, no row differing). KERNEL.60: a twenty-second, ADDRESS's
fixture (scripts/recalc/address.xlsx), and a twenty-third, the owner's second
Excel save of it (address_saved.xlsx, no row differing). KERNEL.68: a
twenty-fourth, the information functions' fixture (scripts/recalc/info.xlsx), and
a twenty-fifth, the owner's second Excel save of it (info_saved.xlsx, no row
differing). KERNEL.70: a twenty-sixth, the owner's Excel save of the formulas
written as typed (typed_saved.xlsx, no row differing). KERNEL.71: two more,
BITAND's, BITOR's and BITXOR's fixture (scripts/recalc/bits.xlsx), and the
owner's Excel save of it (bits_saved.xlsx, no row differing). KERNEL.29: one
more, LET's, LAMBDA's and their helpers' fixture, which the core writes with its
defined names (scripts/recalc/lambda.xlsx), and one more, the owner's Excel save
of it (lambda_saved.xlsx, its third, repaired, one row differing, the recursion its
stop rule keeps, left by name). KERNEL.77: one more, the elementary functions'
fixture (scripts/recalc/elementary.xlsx), and one more, the owner's second Excel
save of it (elementary_saved.xlsx, 28 rows differing, each Excel's arithmetic and
left by name).
#>
param(
    [string]$Impl = '',
    [switch]$Control,
    [switch]$ShowAll,
    # A repository root other than this script's own, so the runner can be
    # pointed at a scratch tree.
    [string]$Root = ''
)

$ErrorActionPreference = 'Stop'
$root = if ($Root -ne '') { $Root } else { Split-Path -Parent $PSScriptRoot }

# ---- the treaty's normalization: LF everywhere, no trailing blank lines ----
function Get-NormalizedText([string]$text) {
    if ($null -eq $text) { return '' }
    $t = $text -replace "`r`n", "`n"
    $t = $t -replace "`r", "`n"
    return $t.TrimEnd("`n")
}
function Read-NormalizedFile([string]$path) {
    return Get-NormalizedText ([System.IO.File]::ReadAllText($path))
}
# A file's bytes, read with sharing that tolerates a workbook open in Excel:
# the owner's live pass has the build golden open while the runner scores,
# and Excel's lock refuses a plain ReadAllBytes (2026-10-03).
function Read-BytesShared([string]$path) {
    $fs = New-Object System.IO.FileStream($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $buf = New-Object byte[] $fs.Length
        $got = 0
        while ($got -lt $buf.Length) {
            $n = $fs.Read($buf, $got, $buf.Length - $got)
            if ($n -le 0) { break }
            $got += $n
        }
        if ($got -ne $buf.Length) { throw "read $got of $($buf.Length) bytes from $path" }
        return ,$buf
    } finally {
        $fs.Dispose()
    }
}
function Get-FormCount([string]$path, [string]$pattern) {
    return @(Select-String -Path $path -Pattern $pattern).Count
}
# The compile oracle's input: the .vla golden without its first line, the
# GENERATED stamp VlaWriteGoldens adds after transpiling (the treaty's
# amendment of 2026-10-01 says why). Written in a scratch directory the
# caller owns, never beside the repository's own files, and returned as a
# path so the result can name what was compiled. Bytes are copied, not
# re-encoded: the file is ASCII and its line endings are left as found.
function Write-CompileInput([string]$golden, [string]$dir) {
    $bytes = [System.IO.File]::ReadAllBytes($golden)
    $i = [Array]::IndexOf($bytes, [byte]10)
    if ($i -lt 0) { throw "no line break in $golden" }
    $rest = New-Object byte[] ($bytes.Length - $i - 1)
    [Array]::Copy($bytes, $i + 1, $rest, 0, $rest.Length)
    $out = Join-Path $dir 'instructions_golden.unstamped.vla'
    [System.IO.File]::WriteAllBytes($out, $rest)
    return $out
}
# Oracle 1's .vla golden less its first line, the same stamp, normalized:
# what translate-vla must reproduce (the amendment of 2026-10-02).
function Read-GoldenLessStamp([string]$path) {
    $bytes = [System.IO.File]::ReadAllBytes($path)
    $i = [Array]::IndexOf($bytes, [byte]10)
    if ($i -lt 0) { throw "no line break in $path" }
    $rest = New-Object byte[] ($bytes.Length - $i - 1)
    [Array]::Copy($bytes, $i + 1, $rest, 0, $rest.Length)
    return Get-NormalizedText ([System.Text.Encoding]::UTF8.GetString($rest))
}
# SHA-256 over a file's non-whitespace bytes, upper-case hex: the stamp an
# expanded phrasebook export carries (EnglishSourceHash; check_rule_coverage.ps1
# reads it the same way).
function Get-NonWhitespaceSha256([string]$path) {
    $raw = [System.IO.File]::ReadAllBytes($path)
    $packed = New-Object byte[] $raw.Length
    $k = 0
    foreach ($b in $raw) {
        if ($b -ne 9 -and $b -ne 10 -and $b -ne 13 -and $b -ne 32) { $packed[$k] = $b; $k++ }
    }
    $out = New-Object byte[] $k
    [Array]::Copy($packed, $out, $k)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { $digest = $sha.ComputeHash($out) } finally { $sha.Dispose() }
    return @{ Hex = (([BitConverter]::ToString($digest)) -replace '-', ''); Count = [long]$k }
}
# Oracle 3's n (the amendment of 2026-10-02): the proof forms the loader runs
# after the phrasebook's own generators expand. With an export beside the
# source (<name>_expanded.vla, written by Export Expanded Phrasebook) the
# forms are counted there, once its source-hash stamp matches the source;
# otherwise the source's own top-level forms are counted.
function Get-ProofCount([string]$root, [string]$relFile, [string]$pattern) {
    $file = Join-Path $root $relFile
    $dir = Split-Path -Parent $file
    $base = [System.IO.Path]::GetFileNameWithoutExtension($file)
    $expanded = Join-Path $dir ($base + '_expanded.vla')
    if (-not (Test-Path $expanded)) {
        return @{ Count = (Get-FormCount $file $pattern); From = ''; Stale = '' }
    }
    $stamp = (Get-Content -LiteralPath $expanded -TotalCount 2)[1]
    $m = [regex]::Match($stamp, 'source-hash:\s*sha256:([0-9A-Fa-f]{64}) over (\d+) non-whitespace bytes')
    $have = Get-NonWhitespaceSha256 $file
    if (-not $m.Success -or $m.Groups[1].Value.ToUpperInvariant() -ne $have.Hex -or [long]$m.Groups[2].Value -ne $have.Count) {
        return @{ Count = 0; From = ($base + '_expanded.vla'); Stale = "$($base)_expanded.vla is stale for $relFile - re-export it (Export Expanded Phrasebook) before scoring" }
    }
    return @{ Count = (Get-FormCount $expanded $pattern); From = ($base + '_expanded.vla'); Stale = '' }
}

# ---- the oracles, as the treaty lists them ----
# A phrasebook proof is a test-success or test-fail form at the top level of
# its line (2026-10-02); an engine proof any (test-<engine> ...) form.
$phrasebookForm = '^\(test-(success|fail)\b'
$engineForm     = '^\s*\(test-'
# A phrasebook holds at least one rule or one proof; a file with neither is
# a library (2026-10-02, LX.15).
$ruleForm       = '^\([a-z]+-vla(-override)?\b'

# A distro's n (KERNEL.2): the proof forms over the books its manifest names
# (the base, the overlay, the dialects), each counted as Get-ProofCount
# counts a file, with the first stale export named.
function Get-DistroProofCount([string]$root, [string]$relFolder) {
    $folder = Join-Path $root $relFolder
    $n = 0; $books = 0
    foreach ($ml in [System.IO.File]::ReadAllLines((Join-Path $folder 'distro.vla'))) {
        $mm = [regex]::Match($ml, '^\s*\((phrasebook|overlay|dialect) "([^"]+)" "([^"]+)"\)')
        if (-not $mm.Success) { continue }
        $full = [System.IO.Path]::GetFullPath((Join-Path $folder ($mm.Groups[3].Value -replace '/', '\')))
        $rel = $full.Substring($root.TrimEnd('\', '/').Length).TrimStart('\', '/') -replace '\\', '/'
        $pc = Get-ProofCount $root $rel $phrasebookForm
        if ($pc.Stale -ne '') { return @{ Count = 0; Books = $books; Stale = $pc.Stale } }
        $n += $pc.Count; $books++
    }
    return @{ Count = $n; Books = $books; Stale = '' }
}

function Get-Oracles([string]$root) {
    $list = New-Object System.Collections.Generic.List[object]
    $list.Add(@{ Kind = 'translate-vla'; Label = 'instructions.txt -> instructions_golden.vla'
                 Input = 'scripts/instructions.txt'; Golden = 'scripts/instructions_golden.vla'
                 Prelude = 'scripts/prelude.vla'; Phrasebook = 'scripts/polyglotta/english.vla'
                 Stamped = $true })   # the golden's first line is the writer's stamp
    $list.Add(@{ Kind = 'translate-vba'; Label = 'instructions.txt -> instructions_golden.vba'
                 Input = 'scripts/instructions.txt'; Golden = 'scripts/instructions_golden.vba'
                 Prelude = 'scripts/prelude.vla'; Phrasebook = 'scripts/polyglotta/english.vla' })
    $list.Add(@{ Kind = 'compile'; Label = 'instructions_golden.vla -> instructions_golden.vba'
                 Input = 'scripts/instructions_golden.vla'; Golden = 'scripts/instructions_golden.vba'
                 Prelude = 'scripts/prelude.vla' })
    $list.Add(@{ Kind = 'build'; Label = 'build/fixture.txt -> build/fixture_golden.xlsx'
                 Input = 'scripts/build/fixture.txt'; Golden = 'scripts/build/fixture_golden.xlsx'
                 Prelude = 'scripts/prelude.vla'; Phrasebook = 'scripts/polyglotta/english.vla'; Into = '' })
    # 2026-10-03 (slice 7d): the same kind, built into a workbook the fixture
    # script made; the golden is the model with the program's sheets added.
    $list.Add(@{ Kind = 'build'; Label = 'build/into.txt into model.xlsx -> build/into_golden.xlsx'
                 Input = 'scripts/build/into.txt'; Golden = 'scripts/build/into_golden.xlsx'
                 Prelude = 'scripts/prelude.vla'; Phrasebook = 'scripts/polyglotta/english.vla'
                 Into = 'scripts/build/model.xlsx' })
    # 2026-10-10 (PORT.13): fills that read another sheet, written one formula
    # a cell as Excel writes them, beside one that stays shared.
    $list.Add(@{ Kind = 'build'; Label = 'build/sheets.txt -> build/sheets_golden.xlsx'
                 Input = 'scripts/build/sheets.txt'; Golden = 'scripts/build/sheets_golden.xlsx'
                 Prelude = 'scripts/prelude.vla'; Phrasebook = 'scripts/polyglotta/english.vla'; Into = '' })
    # 2026-10-03 (PORT.8, slice 8a): the reflect kind, a workbook to its
    # relations as text; the fixture's golden, the two build goldens read
    # back, and the model the into golden was built into.
    $list.Add(@{ Kind = 'reflect'; Label = 'reflect/fixture.xlsx -> reflect/fixture_relations.vla'
                 Input = 'scripts/reflect/fixture.xlsx'; Golden = 'scripts/reflect/fixture_relations.vla' })
    $list.Add(@{ Kind = 'reflect'; Label = 'build/fixture_golden.xlsx -> reflect/build_fixture_relations.vla'
                 Input = 'scripts/build/fixture_golden.xlsx'; Golden = 'scripts/reflect/build_fixture_relations.vla' })
    $list.Add(@{ Kind = 'reflect'; Label = 'build/into_golden.xlsx -> reflect/build_into_relations.vla'
                 Input = 'scripts/build/into_golden.xlsx'; Golden = 'scripts/reflect/build_into_relations.vla' })
    $list.Add(@{ Kind = 'reflect'; Label = 'build/model.xlsx -> reflect/model_relations.vla'
                 Input = 'scripts/build/model.xlsx'; Golden = 'scripts/reflect/model_relations.vla' })
    # 2026-10-04 (the owner's live pass for 8a): the first build golden as
    # Excel 365 saved it, a host's cached values in every formula cell.
    $list.Add(@{ Kind = 'reflect'; Label = 'reflect/saved.xlsx -> reflect/saved_relations.vla'
                 Input = 'scripts/reflect/saved.xlsx'; Golden = 'scripts/reflect/saved_relations.vla' })
    # 2026-10-04 (PORT.8, slice 8c): the fixture's changed copy, and the diff
    # kind, two workbooks to their difference as text.
    $list.Add(@{ Kind = 'reflect'; Label = 'reflect/changed.xlsx -> reflect/changed_relations.vla'
                 Input = 'scripts/reflect/changed.xlsx'; Golden = 'scripts/reflect/changed_relations.vla' })
    $list.Add(@{ Kind = 'diff'; Label = 'fixture_golden.xlsx vs saved.xlsx -> build_fixture_saved_diff.vla'
                 Old = 'scripts/build/fixture_golden.xlsx'; New = 'scripts/reflect/saved.xlsx'; Golden = 'scripts/reflect/build_fixture_saved_diff.vla' })
    $list.Add(@{ Kind = 'diff'; Label = 'model.xlsx vs into_golden.xlsx -> model_into_diff.vla'
                 Old = 'scripts/build/model.xlsx'; New = 'scripts/build/into_golden.xlsx'; Golden = 'scripts/reflect/model_into_diff.vla' })
    $list.Add(@{ Kind = 'diff'; Label = 'fixture.xlsx vs changed.xlsx -> fixture_changed_diff.vla'
                 Old = 'scripts/reflect/fixture.xlsx'; New = 'scripts/reflect/changed.xlsx'; Golden = 'scripts/reflect/fixture_changed_diff.vla' })
    # 2026-10-05 (PORT.8, slice 8d): the audit kind, a workbook to its
    # findings as text.
    $list.Add(@{ Kind = 'audit'; Label = 'reflect/fixture.xlsx -> reflect/fixture_audit.vla'
                 Input = 'scripts/reflect/fixture.xlsx'; Golden = 'scripts/reflect/fixture_audit.vla' })
    $list.Add(@{ Kind = 'audit'; Label = 'reflect/changed.xlsx -> reflect/changed_audit.vla'
                 Input = 'scripts/reflect/changed.xlsx'; Golden = 'scripts/reflect/changed_audit.vla' })
    $list.Add(@{ Kind = 'audit'; Label = 'build/fixture_golden.xlsx -> reflect/build_fixture_audit.vla'
                 Input = 'scripts/build/fixture_golden.xlsx'; Golden = 'scripts/reflect/build_fixture_audit.vla' })
    # 2026-10-05 (PORT.8, slice 8e): the OpenDocument twin of the fixture, in
    # all three kinds.
    $list.Add(@{ Kind = 'reflect'; Label = 'reflect/opendocument.ods -> reflect/opendocument_relations.vla'
                 Input = 'scripts/reflect/opendocument.ods'; Golden = 'scripts/reflect/opendocument_relations.vla' })
    $list.Add(@{ Kind = 'diff'; Label = 'fixture.xlsx vs opendocument.ods -> fixture_opendocument_diff.vla'
                 Old = 'scripts/reflect/fixture.xlsx'; New = 'scripts/reflect/opendocument.ods'; Golden = 'scripts/reflect/fixture_opendocument_diff.vla' })
    $list.Add(@{ Kind = 'audit'; Label = 'reflect/opendocument.ods -> reflect/opendocument_audit.vla'
                 Input = 'scripts/reflect/opendocument.ods'; Golden = 'scripts/reflect/opendocument_audit.vla' })
    # 2026-10-05 (the owner's pass for 8e): the twin as Excel 365 saved it,
    # Excel's own ODF dialect, in all three kinds.
    $list.Add(@{ Kind = 'reflect'; Label = 'reflect/opendocument_saved.ods -> reflect/opendocument_saved_relations.vla'
                 Input = 'scripts/reflect/opendocument_saved.ods'; Golden = 'scripts/reflect/opendocument_saved_relations.vla' })
    $list.Add(@{ Kind = 'diff'; Label = 'opendocument.ods vs opendocument_saved.ods -> opendocument_opendocument_saved_diff.vla'
                 Old = 'scripts/reflect/opendocument.ods'; New = 'scripts/reflect/opendocument_saved.ods'; Golden = 'scripts/reflect/opendocument_opendocument_saved_diff.vla' })
    # 2026-12-17 (PORT.19, slice 2): the ledger against a save of it with rows
    # put in and taken out, and one with a column put in.
    $list.Add(@{ Kind = 'diff'; Label = 'ledger.xlsx vs ledger_rows.xlsx -> ledger_rows_diff.vla'
                 Old = 'scripts/reflect/ledger.xlsx'; New = 'scripts/reflect/ledger_rows.xlsx'; Golden = 'scripts/reflect/ledger_rows_diff.vla' })
    $list.Add(@{ Kind = 'diff'; Label = 'ledger.xlsx vs ledger_columns.xlsx -> ledger_columns_diff.vla'
                 Old = 'scripts/reflect/ledger.xlsx'; New = 'scripts/reflect/ledger_columns.xlsx'; Golden = 'scripts/reflect/ledger_columns_diff.vla' })
    $list.Add(@{ Kind = 'audit'; Label = 'reflect/opendocument_saved.ods -> reflect/opendocument_saved_audit.vla'
                 Input = 'scripts/reflect/opendocument_saved.ods'; Golden = 'scripts/reflect/opendocument_saved_audit.vla' })
    # 2026-10-07 (KERNEL.4): the view kind, a program's window to the view
    # record as text; six windows over the two build fixtures.
    foreach ($v in @(
        @('fixture.txt', 'Frazaro', '',       'fixture_frazaro'),
        @('fixture.txt', 'Output',  'A1:F20', 'fixture_output'),
        @('fixture.txt', 'Output',  'B2:C3',  'fixture_output_b2_c3'),
        @('fixture.txt', 'Data',    '',       'fixture_data'),
        @('into.txt',    'Output',  '',       'into_output'),
        @('into.txt',    'Checks',  '',       'into_checks'))) {
        $win = if ($v[2] -ne '') { ' ' + $v[2] } else { '' }
        $list.Add(@{ Kind = 'view'; Label = ('build/' + $v[0] + ' ' + $v[1] + $win + ' -> view/' + $v[3] + '.vla')
                     Input = ('scripts/build/' + $v[0]); Sheet = $v[1]; Window = $v[2]
                     Golden = ('scripts/view/' + $v[3] + '.vla')
                     Prelude = 'scripts/prelude.vla'; Phrasebook = 'scripts/polyglotta/english.vla' })
    }
    # 2026-10-08 (KERNEL.7): the calc kind, a workbook to its recalculation
    # as text; seven fixtures, the Excel-saved one first.
    foreach ($c in @(
        @('scripts/reflect/saved.xlsx',        'saved_calc'),
        @('scripts/reflect/fixture.xlsx',      'fixture_calc'),
        @('scripts/build/fixture_golden.xlsx', 'build_fixture_calc'),
        @('scripts/reflect/opendocument.ods',  'opendocument_calc'),
        @('scripts/recalc/subset.xlsx',        'subset_calc'),
        @('scripts/recalc/subset_saved.xlsx',  'subset_saved_calc'),
        @('scripts/recalc/edges.xlsx',         'edges_calc'),
        @('scripts/recalc/lookups.xlsx',       'lookups_calc'),
        @('scripts/recalc/lookups_saved.xlsx', 'lookups_saved_calc'),
        @('scripts/recalc/intersect.xlsx',     'intersect_calc'),
        @('scripts/recalc/intersect_saved.xlsx', 'intersect_saved_calc'),
        @('scripts/recalc/texts.xlsx',         'texts_calc'),
        @('scripts/recalc/texts_saved.xlsx',   'texts_saved_calc'),
        @('scripts/recalc/dates.xlsx',         'dates_calc'),
        @('scripts/recalc/dates_saved.xlsx',   'dates_saved_calc'),
        @('scripts/recalc/criteria.xlsx',      'criteria_calc'),
        @('scripts/recalc/criteria_saved.xlsx', 'criteria_saved_calc'),
        @('scripts/recalc/arrays.xlsx',        'arrays_calc'),
        @('scripts/recalc/arrays_saved.xlsx',  'arrays_saved_calc'),
        @('scripts/recalc/formulas.xlsx',      'formulas_calc'),
        @('scripts/recalc/formulas_saved.xlsx', 'formulas_saved_calc'),
        @('scripts/recalc/address.xlsx',       'address_calc'),
        @('scripts/recalc/address_saved.xlsx', 'address_saved_calc'),
        @('scripts/recalc/info.xlsx',          'info_calc'),
        @('scripts/recalc/info_saved.xlsx',    'info_saved_calc'),
        @('scripts/recalc/typed_saved.xlsx',   'typed_saved_calc'),
        @('scripts/recalc/bits.xlsx',          'bits_calc'),
        @('scripts/recalc/bits_saved.xlsx',    'bits_saved_calc'),
        @('scripts/recalc/lambda.xlsx',        'lambda_calc'),
        @('scripts/recalc/lambda_saved.xlsx',  'lambda_saved_calc'),
        @('scripts/recalc/elementary.xlsx',    'elementary_calc'),
        @('scripts/recalc/elementary_saved.xlsx', 'elementary_saved_calc'))) {
        $list.Add(@{ Kind = 'calc'; Label = (($c[0] -replace '^scripts/', '') + ' -> recalc/' + $c[1] + '.vla')
                     Input = $c[0]; Golden = ('scripts/recalc/' + $c[1] + '.vla') })
    }
    # 2026-10-07 (KERNEL.2): the distro kind, a folder proved whole.
    foreach ($dn in @('english', 'espanol')) {
        $list.Add(@{ Kind = 'distro'; Label = ('distros/' + $dn + ' (prove over the folder)'); Folder = ('distros/' + $dn) })
    }
    $list.Add(@{ Kind = 'interpreter'; Label = 'interpreter_golden.txt (needs a workbook model: slice 6)'
                 Golden = 'scripts/interpreter_golden.txt' })
    $pb = Join-Path $root 'scripts/polyglotta'
    foreach ($f in Get-ChildItem -Path $pb -Filter '*.vla' | Sort-Object Name) {
        if ($f.Name -like '*_expanded*') { continue }   # an export, not a source
        $rel = 'scripts/polyglotta/' + $f.Name
        if ((Get-FormCount $f.FullName $ruleForm) -eq 0 -and (Get-FormCount $f.FullName $phrasebookForm) -eq 0) {
            # LX.15: a library of macros, not a phrasebook; inventoried, never scored.
            $list.Add(@{ Kind = 'library'; Label = ('polyglotta/' + $f.Name); File = $rel })
            continue
        }
        $list.Add(@{ Kind = 'prove'; Label = ('polyglotta/' + $f.Name); File = $rel; Pattern = $phrasebookForm })
    }
    $pr = Join-Path $root 'scripts/proofs'
    foreach ($f in Get-ChildItem -Path $pr -Filter '*.vla' | Sort-Object Name) {
        $list.Add(@{ Kind = 'prove'; Label = ('proofs/' + $f.Name); File = ('scripts/proofs/' + $f.Name)
                     Pattern = $engineForm })
    }
    return $list
}

# ---- running an implementation ----
# An implementation's stdout, read as the UTF-8 it writes whatever the
# console's code page (KERNEL.8, slice c: the texts' fixture holds text
# beyond ASCII, which PowerShell would otherwise read by the console's).
function Invoke-Impl([string]$impl, [string[]]$cmdArgs) {
    $global:LASTEXITCODE = 0
    $encoding = $null
    try { $encoding = [Console]::OutputEncoding; [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }
    try {
        $lines = & $impl @cmdArgs
    } finally {
        if ($null -ne $encoding) { try { [Console]::OutputEncoding = $encoding } catch { } }
    }
    $code = $LASTEXITCODE
    if ($null -eq $code) { $code = 0 }
    $text = if ($null -eq $lines) { '' } else { (@($lines) | ForEach-Object { [string]$_ }) -join "`n" }
    return @{ Stdout = $text; ExitCode = [int]$code }
}

function Measure-Oracles([string]$root, [string]$impl, [string]$scratch) {
    $results = New-Object System.Collections.Generic.List[object]
    foreach ($o in Get-Oracles $root) {
        $r = @{ Label = $o.Label; Kind = $o.Kind; Status = 'not attempted'; Detail = '' }
        switch ($o.Kind) {
            { $_ -in 'translate-vla', 'translate-vba' } {
                $golden = Join-Path $root $o.Golden
                $cmdArgs = @($o.Kind, (Join-Path $root $o.Input),
                             '--prelude', (Join-Path $root $o.Prelude),
                             '--phrasebook', (Join-Path $root $o.Phrasebook))
                $run = Invoke-Impl $impl $cmdArgs
                if ($run.ExitCode -eq 3) { break }
                $want = if ($o.Stamped) { Read-GoldenLessStamp $golden } else { Read-NormalizedFile $golden }
                $got  = Get-NormalizedText $run.Stdout
                if ($run.ExitCode -ne 0) { $r.Status = 'FAIL'; $r.Detail = "exit $($run.ExitCode)" }
                elseif ($got -eq $want) { $r.Status = 'PASS'; $r.Detail = "$($want.Length) chars matched" }
                else {
                    $n = [Math]::Min($got.Length, $want.Length); $at = $n
                    for ($i = 0; $i -lt $n; $i++) { if ($got[$i] -ne $want[$i]) { $at = $i; break } }
                    $r.Status = 'FAIL'; $r.Detail = "differs at char $at of $($want.Length)"
                }
            }
            'compile' {
                $golden = Join-Path $root $o.Golden
                $program = Write-CompileInput (Join-Path $root $o.Input) $scratch
                $run = Invoke-Impl $impl @('compile', $program, '--prelude', (Join-Path $root $o.Prelude))
                if ($run.ExitCode -eq 3) { break }
                $want = Read-NormalizedFile $golden
                $got  = Get-NormalizedText $run.Stdout
                if ($run.ExitCode -ne 0) { $r.Status = 'FAIL'; $r.Detail = "exit $($run.ExitCode) on $program" }
                elseif ($got -eq $want) { $r.Status = 'PASS'; $r.Detail = "$($want.Length) chars matched from $program" }
                else {
                    $n = [Math]::Min($got.Length, $want.Length); $at = $n
                    for ($i = 0; $i -lt $n; $i++) { if ($got[$i] -ne $want[$i]) { $at = $i; break } }
                    $r.Status = 'FAIL'; $r.Detail = "differs at char $at of $($want.Length), compiled from $program"
                }
            }
            'build' {
                # A workbook is bytes: no normalization, the first differing
                # byte named. The file is written in the scratch directory and
                # left there, so a FAIL can name what was built.
                $golden = Join-Path $root $o.Golden
                $built = Join-Path $scratch ([System.IO.Path]::GetFileNameWithoutExtension($o.Golden) + '.built.xlsx')
                if (Test-Path $built) { Remove-Item $built -Force }
                $buildArgs = @('build', (Join-Path $root $o.Input),
                               '--prelude', (Join-Path $root $o.Prelude),
                               '--phrasebook', (Join-Path $root $o.Phrasebook),
                               '--out', $built)
                if ($o.Into -ne '') { $buildArgs += @('--into', (Join-Path $root $o.Into)) }
                $run = Invoke-Impl $impl $buildArgs
                if ($run.ExitCode -eq 3) { break }
                if ($run.ExitCode -ne 0) { $r.Status = 'FAIL'; $r.Detail = "exit $($run.ExitCode)"; break }
                if (-not (Test-Path $built)) { $r.Status = 'FAIL'; $r.Detail = "exit 0 but nothing written at $built"; break }
                $want = Read-BytesShared $golden
                $got = Read-BytesShared $built
                $n = [Math]::Min($got.Length, $want.Length); $at = $n
                for ($i = 0; $i -lt $n; $i++) { if ($got[$i] -ne $want[$i]) { $at = $i; break } }
                if ($at -eq $n -and $got.Length -eq $want.Length) {
                    # 2026-10-03 (slice 7c): what was built must also verify as its own build.
                    $rb = Invoke-Impl $impl @('rebuild', $built,
                                              '--prelude', (Join-Path $root $o.Prelude),
                                              '--phrasebook', (Join-Path $root $o.Phrasebook))
                    if ($rb.ExitCode -eq 0) { $r.Status = 'PASS'; $r.Detail = "$($want.Length) bytes matched; rebuild says yes" }
                    else { $r.Status = 'FAIL'; $r.Detail = "$($want.Length) bytes matched, but rebuild exited $($rb.ExitCode): $(($rb.Stdout -split "`n") | Select-Object -Last 1)" }
                }
                else { $r.Status = 'FAIL'; $r.Detail = "differs at byte $at of $($want.Length), built at $built" }
            }
            'reflect' {
                # 2026-10-03 (PORT.8, slice 8a): the relations as text, normalized
                # as the translate kinds are; the golden carries no stamp.
                $golden = Join-Path $root $o.Golden
                $run = Invoke-Impl $impl @('reflect', (Join-Path $root $o.Input))
                if ($run.ExitCode -eq 3) { break }
                $want = Read-NormalizedFile $golden
                $got  = Get-NormalizedText $run.Stdout
                if ($run.ExitCode -ne 0) { $r.Status = 'FAIL'; $r.Detail = "exit $($run.ExitCode)" }
                elseif ($got -eq $want) { $r.Status = 'PASS'; $r.Detail = "$($want.Length) chars matched" }
                else {
                    $n = [Math]::Min($got.Length, $want.Length); $at = $n
                    for ($i = 0; $i -lt $n; $i++) { if ($got[$i] -ne $want[$i]) { $at = $i; break } }
                    $r.Status = 'FAIL'; $r.Detail = "differs at char $at of $($want.Length)"
                }
            }
            'audit' {
                # 2026-10-05 (PORT.8, slice 8d): a workbook to its findings as
                # text, normalized as the reflect kind is; the door exits 0
                # findings or none, and the golden carries no stamp.
                $golden = Join-Path $root $o.Golden
                $run = Invoke-Impl $impl @('audit', (Join-Path $root $o.Input))
                if ($run.ExitCode -eq 3) { break }
                $want = Read-NormalizedFile $golden
                $got  = Get-NormalizedText $run.Stdout
                if ($run.ExitCode -ne 0) { $r.Status = 'FAIL'; $r.Detail = "exit $($run.ExitCode)" }
                elseif ($got -eq $want) { $r.Status = 'PASS'; $r.Detail = "$($want.Length) chars matched" }
                else {
                    $n = [Math]::Min($got.Length, $want.Length); $at = $n
                    for ($i = 0; $i -lt $n; $i++) { if ($got[$i] -ne $want[$i]) { $at = $i; break } }
                    $r.Status = 'FAIL'; $r.Detail = "differs at char $at of $($want.Length)"
                }
            }
            'view' {
                # 2026-10-07 (KERNEL.4): a program's window to the view record as
                # text, normalized as the reflect kind is; the corpus prelude and
                # phrasebook named, as the build kind names them, since the record
                # is drawn from the program's build in memory; no stamp.
                $golden = Join-Path $root $o.Golden
                $viewArgs = @('view', (Join-Path $root $o.Input), '--sheet', $o.Sheet)
                if ($o.Window -ne '') { $viewArgs += @('--window', $o.Window) }
                $viewArgs += @('--prelude', (Join-Path $root $o.Prelude), '--phrasebook', (Join-Path $root $o.Phrasebook))
                $run = Invoke-Impl $impl $viewArgs
                if ($run.ExitCode -eq 3) { break }
                $want = Read-NormalizedFile $golden
                $got  = Get-NormalizedText $run.Stdout
                if ($run.ExitCode -ne 0) { $r.Status = 'FAIL'; $r.Detail = "exit $($run.ExitCode)" }
                elseif ($got -eq $want) { $r.Status = 'PASS'; $r.Detail = "$($want.Length) chars matched" }
                else {
                    $n = [Math]::Min($got.Length, $want.Length); $at = $n
                    for ($i = 0; $i -lt $n; $i++) { if ($got[$i] -ne $want[$i]) { $at = $i; break } }
                    $r.Status = 'FAIL'; $r.Detail = "differs at char $at of $($want.Length)"
                }
            }
            'calc' {
                # 2026-10-08 (KERNEL.7): a workbook to its recalculation as text,
                # normalized as the reflect kind is; the door exits 0 agree or
                # differ, and the golden carries no stamp.
                $golden = Join-Path $root $o.Golden
                $run = Invoke-Impl $impl @('calc', (Join-Path $root $o.Input))
                if ($run.ExitCode -eq 3) { break }
                $want = Read-NormalizedFile $golden
                $got  = Get-NormalizedText $run.Stdout
                if ($run.ExitCode -ne 0) { $r.Status = 'FAIL'; $r.Detail = "exit $($run.ExitCode)" }
                elseif ($got -eq $want) { $r.Status = 'PASS'; $r.Detail = "$($want.Length) chars matched" }
                else {
                    $n = [Math]::Min($got.Length, $want.Length); $at = $n
                    for ($i = 0; $i -lt $n; $i++) { if ($got[$i] -ne $want[$i]) { $at = $i; break } }
                    $r.Status = 'FAIL'; $r.Detail = "differs at char $at of $($want.Length)"
                }
            }
            'diff' {
                # 2026-10-04 (PORT.8, slice 8c): two workbooks to their difference
                # as text, normalized as the reflect kind is; the door exits 0
                # whether or not the files differ, and the golden carries no stamp.
                $golden = Join-Path $root $o.Golden
                $run = Invoke-Impl $impl @('diff', (Join-Path $root $o.Old), (Join-Path $root $o.New))
                if ($run.ExitCode -eq 3) { break }
                $want = Read-NormalizedFile $golden
                $got  = Get-NormalizedText $run.Stdout
                if ($run.ExitCode -ne 0) { $r.Status = 'FAIL'; $r.Detail = "exit $($run.ExitCode)" }
                elseif ($got -eq $want) { $r.Status = 'PASS'; $r.Detail = "$($want.Length) chars matched" }
                else {
                    $n = [Math]::Min($got.Length, $want.Length); $at = $n
                    for ($i = 0; $i -lt $n; $i++) { if ($got[$i] -ne $want[$i]) { $at = $i; break } }
                    $r.Status = 'FAIL'; $r.Detail = "differs at char $at of $($want.Length)"
                }
            }
            'prove' {
                $file = Join-Path $root $o.File
                $run = Invoke-Impl $impl @('prove', $file)
                if ($run.ExitCode -eq 3) { break }
                $pc = Get-ProofCount $root $o.File $o.Pattern
                if ($pc.Stale -ne '') { $r.Status = 'FAIL'; $r.Detail = $pc.Stale; break }
                $n = $pc.Count
                $last = (Get-NormalizedText $run.Stdout) -split "`n" | Select-Object -Last 1
                if ($run.ExitCode -eq 0 -and $last -match "^PASS (\d+)/(\d+)$" -and [int]$Matches[1] -eq $n -and [int]$Matches[2] -eq $n) {
                    $r.Status = 'PASS'; $r.Detail = "$n proof(s)"
                } else {
                    $r.Status = 'FAIL'; $r.Detail = "exit $($run.ExitCode), last line '$last', $n proof(s) expected"
                }
            }
            'distro' {
                # 2026-10-07 (KERNEL.2): a distro folder proved whole; n is the sum
                # over the books its manifest names (the base, the overlay, the
                # dialects), each counted as the prove kind counts a file.
                $folder = Join-Path $root $o.Folder
                $run = Invoke-Impl $impl @('prove', $folder)
                if ($run.ExitCode -eq 3) { break }
                $counted = Get-DistroProofCount $root $o.Folder
                if ($counted.Stale -ne '') { $r.Status = 'FAIL'; $r.Detail = $counted.Stale; break }
                $n = $counted.Count
                $last = (Get-NormalizedText $run.Stdout) -split "`n" | Select-Object -Last 1
                if ($run.ExitCode -eq 0 -and $last -match "^PASS (\d+)/(\d+)$" -and [int]$Matches[1] -eq $n -and [int]$Matches[2] -eq $n) {
                    $r.Status = 'PASS'; $r.Detail = "$n proof(s) over $($counted.Books) book(s)"
                } else {
                    $r.Status = 'FAIL'; $r.Detail = "exit $($run.ExitCode), last line '$last', $n proof(s) expected"
                }
            }
            'library' { $r.Status = 'library'; $r.Detail = 'a library of macros, not a phrasebook: no rule, no proof; inventoried, not scored' }
            default { $r.Detail = 'inventoried, not scored' }
        }
        $results.Add($r)
    }
    return $results
}

function Write-Results($results, [switch]$all) {
    $fails = 0; $passes = 0; $skipped = 0; $libraries = 0
    foreach ($r in $results) {
        switch ($r.Status) { 'PASS' { $passes++ } 'FAIL' { $fails++ } 'library' { $libraries++ } default { $skipped++ } }
        if ($all -or $r.Status -eq 'FAIL') {
            Write-Host ("  {0,-13} {1,-60} {2}" -f $r.Status, $r.Label, $r.Detail)
        }
    }
    $line = "prove: {0} passed, {1} failed, {2} not attempted" -f $passes, $fails, $skipped
    if ($libraries -gt 0) { $line += ", {0} library" -f $libraries }
    Write-Host $line
    return $fails
}

# ---- the control: a fake implementation and its mutant ----
function Write-FakeImpl([string]$path, [string]$root, [bool]$mutant) {
    $pb = $phrasebookForm; $en = $engineForm
    $body = @"
param([Parameter(ValueFromRemainingArguments=`$true)][string[]]`$a)
`$kind = `$a[0]
`$root = '$($root -replace "'", "''")'
`$mutant = `$$($mutant.ToString().ToLower())
switch (`$kind) {
    'translate-vla' {
        # The golden less its first line, the writer's stamp (2026-10-02).
        `$b = [System.IO.File]::ReadAllBytes((Join-Path `$root 'scripts/instructions_golden.vla'))
        `$i = [Array]::IndexOf(`$b, [byte]10)
        `$g = [System.Text.Encoding]::UTF8.GetString(`$b, `$i + 1, `$b.Length - `$i - 1)
    }
    'translate-vba' { `$g = [System.IO.File]::ReadAllText((Join-Path `$root 'scripts/instructions_golden.vba')) }
    'compile'       { `$g = [System.IO.File]::ReadAllText((Join-Path `$root 'scripts/instructions_golden.vba')) }
    'prove' {
        if (Test-Path -LiteralPath `$a[1] -PathType Container) {
            # A distro folder (2026-10-07, KERNEL.2): each book the manifest names,
            # n counted as a file's is below, one PASS line a book and the total.
            `$total = 0
            foreach (`$ml in [System.IO.File]::ReadAllLines((Join-Path `$a[1] 'distro.vla'))) {
                `$mm = [regex]::Match(`$ml, '^\s*\((phrasebook|overlay|dialect) "([^"]+)" "([^"]+)"\)')
                if (-not `$mm.Success) { continue }
                `$bp = [System.IO.Path]::GetFullPath((Join-Path `$a[1] (`$mm.Groups[3].Value -replace '/', '\')))
                `$bexp = Join-Path (Split-Path -Parent `$bp) ([System.IO.Path]::GetFileNameWithoutExtension(`$bp) + '_expanded.vla')
                `$bc = if (Test-Path `$bexp) { `$bexp } else { `$bp }
                `$bn = @(Select-String -Path `$bc -Pattern '$pb').Count
                Write-Output ("{0}: PASS {1}/{1}" -f `$mm.Groups[2].Value, `$bn)
                `$total += `$bn
            }
            if (`$mutant) { Write-Output "FAIL 1/`$total"; exit 1 } else { Write-Output "PASS `$total/`$total"; exit 0 }
        }
        `$pattern = if (`$a[1] -like '*polyglotta*') { '$pb' } else { '$en' }
        # n as the treaty counts it: the expanded export beside the source, where there is one.
        `$exp = Join-Path (Split-Path -Parent `$a[1]) ([System.IO.Path]::GetFileNameWithoutExtension(`$a[1]) + '_expanded.vla')
        `$counted = if (Test-Path `$exp) { `$exp } else { `$a[1] }
        `$n = @(Select-String -Path `$counted -Pattern `$pattern).Count
        if (`$mutant) { Write-Output "FAIL 1/`$n"; exit 1 } else { Write-Output "PASS `$n/`$n"; exit 0 }
    }
    'build' {
        # The golden copied to --out (the second golden when --into is given,
        # 2026-10-03 slice 7d); the mutant with one byte changed.
        `$dst = `$a[[Array]::IndexOf(`$a, '--out') + 1]
        `$which = if (`$a -contains '--into') { 'scripts/build/into_golden.xlsx' } elseif (`$a[1] -like '*sheets.txt') { 'scripts/build/sheets_golden.xlsx' } else { 'scripts/build/fixture_golden.xlsx' }
        `$fs = New-Object System.IO.FileStream((Join-Path `$root `$which), [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        `$b = New-Object byte[] `$fs.Length
        [void]`$fs.Read(`$b, 0, `$b.Length)
        `$fs.Dispose()
        if (`$mutant) { `$b[100] = `$b[100] -bxor 1 }
        [System.IO.File]::WriteAllBytes(`$dst, `$b)
        exit 0
    }
    'rebuild' {
        # Yes when the file is one of the goldens byte for byte, no otherwise (2026-10-03, slice 7c).
        `$f = [System.IO.File]::ReadAllBytes(`$a[1])
        `$same = `$false
        foreach (`$which in @('scripts/build/fixture_golden.xlsx', 'scripts/build/into_golden.xlsx', 'scripts/build/sheets_golden.xlsx')) {
            `$p = Join-Path `$root `$which
            if (-not (Test-Path `$p)) { continue }
            `$fs = New-Object System.IO.FileStream(`$p, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            `$g = New-Object byte[] `$fs.Length
            [void]`$fs.Read(`$g, 0, `$g.Length)
            `$fs.Dispose()
            if (`$f.Length -ne `$g.Length) { continue }
            `$eq = `$true
            for (`$i = 0; `$i -lt `$f.Length; `$i++) { if (`$f[`$i] -ne `$g[`$i]) { `$eq = `$false; break } }
            if (`$eq) { `$same = `$true; break }
        }
        if (`$same) { Write-Output 'This workbook was built from these sentences by the fake: yes.'; exit 0 }
        Write-Output 'This workbook was built from these sentences by the fake: no.'; exit 1
    }
    'reflect' {
        # The golden beside the fixture, by the fixture's name (2026-10-03, PORT.8 slice 8a).
        `$base = [System.IO.Path]::GetFileNameWithoutExtension(`$a[1])
        `$which = switch (`$base) {
            'fixture'        { 'scripts/reflect/fixture_relations.vla' }
            'fixture_golden' { 'scripts/reflect/build_fixture_relations.vla' }
            'into_golden'    { 'scripts/reflect/build_into_relations.vla' }
            'model'          { 'scripts/reflect/model_relations.vla' }
            'saved'          { 'scripts/reflect/saved_relations.vla' }
            'changed'        { 'scripts/reflect/changed_relations.vla' }
            'opendocument'   { 'scripts/reflect/opendocument_relations.vla' }
            'opendocument_saved' { 'scripts/reflect/opendocument_saved_relations.vla' }
            default          { exit 3 }
        }
        `$g = [System.IO.File]::ReadAllText((Join-Path `$root `$which))
    }
    'diff' {
        # The golden of the pair, by the new file's name (2026-10-04, PORT.8 slice 8c).
        `$base = [System.IO.Path]::GetFileNameWithoutExtension(`$a[2])
        `$which = switch (`$base) {
            'saved'        { 'scripts/reflect/build_fixture_saved_diff.vla' }
            'into_golden'  { 'scripts/reflect/model_into_diff.vla' }
            'changed'      { 'scripts/reflect/fixture_changed_diff.vla' }
            'opendocument' { 'scripts/reflect/fixture_opendocument_diff.vla' }
            'opendocument_saved' { 'scripts/reflect/opendocument_opendocument_saved_diff.vla' }
            default        { exit 3 }
        }
        `$g = [System.IO.File]::ReadAllText((Join-Path `$root `$which))
    }
    'audit' {
        # The golden beside the fixture, by the fixture's name (2026-10-05, PORT.8 slice 8d).
        `$base = [System.IO.Path]::GetFileNameWithoutExtension(`$a[1])
        `$which = switch (`$base) {
            'fixture'        { 'scripts/reflect/fixture_audit.vla' }
            'changed'        { 'scripts/reflect/changed_audit.vla' }
            'fixture_golden' { 'scripts/reflect/build_fixture_audit.vla' }
            'opendocument'   { 'scripts/reflect/opendocument_audit.vla' }
            'opendocument_saved' { 'scripts/reflect/opendocument_saved_audit.vla' }
            default          { exit 3 }
        }
        `$g = [System.IO.File]::ReadAllText((Join-Path `$root `$which))
    }
    'calc' {
        # The golden beside the fixture, by the fixture's name (2026-10-08, KERNEL.7).
        `$base = [System.IO.Path]::GetFileNameWithoutExtension(`$a[1])
        `$which = switch (`$base) {
            'saved'          { 'scripts/recalc/saved_calc.vla' }
            'fixture'        { 'scripts/recalc/fixture_calc.vla' }
            'fixture_golden' { 'scripts/recalc/build_fixture_calc.vla' }
            'opendocument'   { 'scripts/recalc/opendocument_calc.vla' }
            'subset'         { 'scripts/recalc/subset_calc.vla' }
            'subset_saved'   { 'scripts/recalc/subset_saved_calc.vla' }
            'edges'          { 'scripts/recalc/edges_calc.vla' }
            'lookups'        { 'scripts/recalc/lookups_calc.vla' }
            'lookups_saved'  { 'scripts/recalc/lookups_saved_calc.vla' }
            'intersect'      { 'scripts/recalc/intersect_calc.vla' }
            'intersect_saved' { 'scripts/recalc/intersect_saved_calc.vla' }
            'texts'          { 'scripts/recalc/texts_calc.vla' }
            'texts_saved'    { 'scripts/recalc/texts_saved_calc.vla' }
            'dates'          { 'scripts/recalc/dates_calc.vla' }
            'dates_saved'    { 'scripts/recalc/dates_saved_calc.vla' }
            'criteria'       { 'scripts/recalc/criteria_calc.vla' }
            'criteria_saved' { 'scripts/recalc/criteria_saved_calc.vla' }
            'arrays'         { 'scripts/recalc/arrays_calc.vla' }
            'arrays_saved'   { 'scripts/recalc/arrays_saved_calc.vla' }
            'formulas'       { 'scripts/recalc/formulas_calc.vla' }
            'formulas_saved' { 'scripts/recalc/formulas_saved_calc.vla' }
            'address'        { 'scripts/recalc/address_calc.vla' }
            'address_saved'  { 'scripts/recalc/address_saved_calc.vla' }
            'info'           { 'scripts/recalc/info_calc.vla' }
            'info_saved'     { 'scripts/recalc/info_saved_calc.vla' }
            'typed_saved'    { 'scripts/recalc/typed_saved_calc.vla' }
            'bits'           { 'scripts/recalc/bits_calc.vla' }
            'bits_saved'     { 'scripts/recalc/bits_saved_calc.vla' }
            'lambda'         { 'scripts/recalc/lambda_calc.vla' }
            'lambda_saved'   { 'scripts/recalc/lambda_saved_calc.vla' }
            'elementary'     { 'scripts/recalc/elementary_calc.vla' }
            'elementary_saved' { 'scripts/recalc/elementary_saved_calc.vla' }
            default          { exit 3 }
        }
        `$g = [System.IO.File]::ReadAllText((Join-Path `$root `$which))
    }
    'view' {
        # The golden of the window, by the program's name, the sheet and the window (2026-10-07, KERNEL.4).
        `$base = [System.IO.Path]::GetFileNameWithoutExtension(`$a[1])
        `$sheet = ''; `$window = ''
        for (`$i = 2; `$i -lt `$a.Count - 1; `$i++) { if (`$a[`$i] -eq '--sheet') { `$sheet = `$a[`$i + 1] }; if (`$a[`$i] -eq '--window') { `$window = `$a[`$i + 1] } }
        `$which = switch ("`$base|`$sheet|`$window") {
            'fixture|Frazaro|'      { 'scripts/view/fixture_frazaro.vla' }
            'fixture|Output|A1:F20' { 'scripts/view/fixture_output.vla' }
            'fixture|Output|B2:C3'  { 'scripts/view/fixture_output_b2_c3.vla' }
            'fixture|Data|'         { 'scripts/view/fixture_data.vla' }
            'into|Output|'          { 'scripts/view/into_output.vla' }
            'into|Checks|'          { 'scripts/view/into_checks.vla' }
            default                 { exit 3 }
        }
        `$g = [System.IO.File]::ReadAllText((Join-Path `$root `$which))
    }
    default { exit 3 }
}
# The mutant: one character changed inside a long golden, one appended to
# a short one (2026-10-05: the audit kind's three-line golden).
if (`$mutant) { if (`$g.Length -gt 200) { `$g = `$g.Substring(0, 100) + 'X' + `$g.Substring(101) } else { `$g = `$g + 'X' } }
Write-Output `$g
exit 0
"@
    [System.IO.File]::WriteAllText($path, $body)
}

if ($Control) {
    $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('frazaro_prove_' + [System.IO.Path]::GetRandomFileName())
    New-Item -ItemType Directory -Path $tmp | Out-Null
    try {
        $fake = Join-Path $tmp 'fake.ps1'; $mut = Join-Path $tmp 'mutant.ps1'
        Write-FakeImpl $fake $root $false
        Write-FakeImpl $mut  $root $true
        Write-Host 'prove -Control: the fake implementation (answers from the goldens) must pass'
        $f1 = Write-Results (Measure-Oracles $root $fake $tmp) -all:$ShowAll
        Write-Host 'prove -Control: the mutant (one byte changed, one proof failed) must fail'
        $res2 = Measure-Oracles $root $mut $tmp
        $f2 = Write-Results $res2 -all:$ShowAll
        $attempted = @($res2 | Where-Object { $_.Status -in 'PASS', 'FAIL' }).Count
        if ($f1 -eq 0 -and $f2 -eq $attempted -and $attempted -gt 0) {
            Write-Host "OK: control passed every attempted oracle; mutant failed all $attempted of them"
            exit 0
        }
        Write-Host "FAIL: control failures $f1 (want 0); mutant failures $f2 (want $attempted)"
        exit 1
    } finally {
        Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
    }
}

if ($Impl -ne '') {
    if (-not (Test-Path $Impl)) { Write-Host "FAIL: no implementation at $Impl"; exit 1 }
    # The compile oracle's stamp-less input is written here and left in
    # place, so a FAIL line can name a file that still exists afterwards.
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('frazaro_prove_' + [System.IO.Path]::GetRandomFileName())
    New-Item -ItemType Directory -Path $scratch | Out-Null
    $fails = Write-Results (Measure-Oracles $root $Impl $scratch) -all:$ShowAll
    if ($fails -gt 0) { exit 1 }
    exit 0
}

# ---- inventory ----
$missing = 0
Write-Host 'prove: the oracles (conformance/README.md)'
foreach ($o in Get-Oracles $root) {
    switch ($o.Kind) {
        'prove' {
            $pc = Get-ProofCount $root $o.File $o.Pattern
            if ($pc.Stale -ne '') {
                $missing++
                Write-Host ("  {0,-13} {1,-44} STALE: {2}" -f $o.Kind, $o.Label, $pc.Stale)
            } else {
                $note = if ($pc.From -ne '') { " (counted in $($pc.From))" } else { '' }
                Write-Host ("  {0,-13} {1,-44} {2,6} proof form(s){3}" -f $o.Kind, $o.Label, $pc.Count, $note)
            }
        }
        'library' {
            Write-Host ("  {0,-13} {1,-44} a library of macros, not a phrasebook; not scored" -f $o.Kind, $o.Label)
        }
        'distro' {
            $dc = Get-DistroProofCount $root $o.Folder
            if ($dc.Stale -ne '') {
                $missing++
                Write-Host ("  {0,-13} {1,-44} STALE: {2}" -f $o.Kind, $o.Label, $dc.Stale)
            } else {
                Write-Host ("  {0,-13} {1,-44} {2,6} proof form(s) over {3} book(s)" -f $o.Kind, $o.Label, $dc.Count, $dc.Books)
            }
        }
        default {
            $p = Join-Path $root $o.Golden
            if (Test-Path $p) {
                Write-Host ("  {0,-13} {1,-44} {2,6} bytes" -f $o.Kind, $o.Label, (Get-Item $p).Length)
            } else { $missing++; Write-Host ("  {0,-13} {1,-44} MISSING" -f $o.Kind, $o.Label) }
        }
    }
}
if ($missing -gt 0) { Write-Host "FAIL: $missing oracle file(s) missing or stale"; exit 1 }
Write-Host 'OK: every oracle file is present; score an implementation with -Impl, or prove this runner with -Control'
exit 0
