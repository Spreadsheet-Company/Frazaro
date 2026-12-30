<#
check_data_exports.ps1 - the exported data files agree with their VBA sources.

WHY: PORT.5 gave the core two catalogues as data, each exported once from the
VBA that stays their source, and PORT.6 (slice 6a) two more, the English
engine's word tables and name lists:

    vla-lang/data/headtable.vla   from src/VLA_HeadTable.bas       (tools/export_headtable.ps1)
    vla-lang/data/messages.vla    from src/VLA_Messages.bas        (tools/export_messages.ps1 -Half language)
    core/data/messages.vla        from src/VLA_Messages.bas        (tools/export_messages.ps1 -Half core)
    core/data/words.vla       from src/VLA_English.bas         (tools/export_words.ps1)
    core/data/names.vla       from src/VLA_SentenceEngine.bas  (tools/export_names.ps1)

Since 2026-10-08 (PORT.12) the head table and the language's families of the
catalogue (vla, interp, lint, view) are the language crate's, under
vla-lang/data/, and the catalogue is two files written by the one exporter
from the one VBA source, each half held here with its own floor.

Two copies of one list, and nothing mechanical to hold them together, is the
shape check_devrig_mods_parity.ps1 was written for after eight recurrences
of the same drift. Here the drift would be quieter still: a new refusal id
or a new head word lands in the VBA, the VBA tests pass, and the core goes on
refusing with yesterday's catalogue until a proof under the treaty's fifth
oracle fails on a machine without Excel. This check runs each exporter again
in memory and compares its text with the file on disk, so the drift fails
here, on every push, with the one-line fix named.

ALSO HELD: each export's entry count as a floor that never goes down (the
house style's hardcoded, reviewable number). An exporter whose pattern stops
matching a reshaped VBA line would quietly export fewer entries, and a file
regenerated from it would agree with it perfectly; the floor is what catches
that.

House style (tools/check_*.ps1): PowerShell 5.1, host-free, no Excel, no COM,
no network; exit 0 clean, exit 1 with every difference named.

Usage:  powershell -File tools\check_data_exports.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot

# --- the floors: raise them when an entry is added, never lower them --------
$floors = @{
    'vla-lang/data/headtable.vla' = 66    # one row per core form (VLA_HeadTable.bas, IN5.0: 65; the language's crate since PORT.12; 66 with VLA.4's for-each-row)
    'vla-lang/data/messages.vla'  = 290   # the language's half of the catalogue (PORT.12, 2026-10-08: the vla, interp, lint and view families, 176; 178 with KERNEL.7's two calc refusals; 192 with KERNEL.22's grid family of eleven, two view refusals and a third calc; 196 with VLA.1's vla-form-too-deep, vla-macro-expansion-too-large, calc-formula-too-deep and calc-formula-too-long; 204 with VLA.3's eight, the expand-time object model's; 217 with VLA.4's thirteen, the formula syntax's; 226 with VLA.5's six, the loop's and assoc-expand's, the grid's three of KERNEL.47 and KERNEL.50 before them; 236 with VLA.6's ten, define's seven and the reading of one reference on a sheet's three; 237 with VLA.15's vla-reference-whole-line; 248 with VLA.9's eleven, the definition's six and the call's five; 255 with VLA.10's seven; 259 with KERNEL.70's grid-dynamic-range, KERNEL.58's two grid refusals and VLA.16's vla-each-entry-shape; 260 with VLA.17's vla-formula-not-called-in-place; 264 with VLA.18's two and KERNEL.29's two grid refusals; 279 with VLA.8's fifteen, a function's definition's eight, a macro's one, a call's four and let-expand's two; 280 with KERNEL.55's calc-spill-unbounded, counted at VLA.11; 284 with VLA.11's four, a macro's second definition and a door's three; 287 with its second slice's three, a binder at a head and call-expand's two; 288 with KERNEL.55's grid-write-block; 290 with VLA.11's third slice's two, a free word in a formula and a formula's own name taken)
    'core/data/messages.vla'      = 420   # the core's half: one entry per refusal id outside the language's families (VLA_Messages.bas, LX.14; 584 with PORT.7's ten; 587 with PORT.8's three; 588 with SEC.15's build-formula-egress; 590 with KERNEL.4's two view refusals; 592 with KERNEL.2's two distro refusals; 416 of them once PORT.12 moved the language's 176 to vla-lang/data/; 417 with U.32's ide-undo-roster-unreadable; 419 with U.34's two, ide-sheet-is-frazaros and ide-sheet-name-is-frazaros; 420 with SEC.35's sec35-closed-to-cells)
    'core/data/words.vla'         = 155   # one entry per word-table row (VLA_English.bas, LX.14; PORT.6 2026-10-02: 113; 154 with LE.12's forty-one words that negate; 155 with its hint for an apostrophe inside a word)
    'core/data/names.vla'         = 218   # one entry per name-list row (VLA_SentenceEngine.bas; PORT.6 2026-10-02: 211; U.31, the seven reserved words: 218)
}
$exports = @(
    @{ Data = 'vla-lang/data/headtable.vla'; Script = 'tools/export_headtable.ps1'; Args = @{};                      Form = '^\(head ' },
    @{ Data = 'vla-lang/data/messages.vla';  Script = 'tools/export_messages.ps1';  Args = @{ Half = 'language' }; Form = '^\(message ' },
    @{ Data = 'core/data/messages.vla';      Script = 'tools/export_messages.ps1';  Args = @{ Half = 'core' };     Form = '^\(message ' },
    @{ Data = 'core/data/words.vla';         Script = 'tools/export_words.ps1';     Args = @{};                      Form = '^\([a-z-]+ ' },
    @{ Data = 'core/data/names.vla';         Script = 'tools/export_names.ps1';     Args = @{};                      Form = '^\([a-z-]+ ' }
)

function Get-NormalizedLines([string]$text) {
    $t = $text -replace "`r`n", "`n" -replace "`r", "`n"
    return $t.TrimEnd("`n") -split "`n"
}

$failed = New-Object System.Collections.Generic.List[string]
Write-Output '=== DATA EXPORTS (the VBA is the source; the .vla is its export) ==='
foreach ($e in $exports) {
    $dataPath = Join-Path $repoRoot $e.Data
    $scriptPath = Join-Path $repoRoot $e.Script
    if (-not (Test-Path $dataPath)) {
        Write-Output ("  {0,-24} MISSING  FAIL" -f $e.Data)
        $failed.Add("$($e.Data) is missing - run powershell -File $($e.Script)")
        continue
    }
    $extra = $e.Args
    $want = Get-NormalizedLines (& $scriptPath -Print @extra | Out-String)
    $have = Get-NormalizedLines ([System.IO.File]::ReadAllText($dataPath))
    $entries = @($have | Where-Object { $_ -match $e.Form }).Count
    $n = [Math]::Max($want.Count, $have.Count)
    $firstDiff = -1
    for ($i = 0; $i -lt $n; $i++) {
        $w = if ($i -lt $want.Count) { $want[$i] } else { '<end of export>' }
        $h = if ($i -lt $have.Count) { $have[$i] } else { '<end of file>' }
        if ($w -cne $h) { $firstDiff = $i; break }
    }
    if ($firstDiff -ge 0) {
        Write-Output ("  {0,-24} {1,4} entries  DRIFTED at line {2}  FAIL" -f $e.Data, $entries, ($firstDiff + 1))
        Write-Output ("      file:   {0}" -f $have[[Math]::Min($firstDiff, $have.Count - 1)])
        Write-Output ("      source: {0}" -f $want[[Math]::Min($firstDiff, $want.Count - 1)])
        $failed.Add("$($e.Data) has drifted from its VBA source - run powershell -File $($e.Script) and commit the result")
    } elseif ($entries -lt $floors[$e.Data]) {
        Write-Output ("  {0,-24} {1,4} entries  BELOW THE FLOOR of {2}  FAIL" -f $e.Data, $entries, $floors[$e.Data])
        $failed.Add("$($e.Data) holds $entries entries, below its floor of $($floors[$e.Data]) - an exporter pattern has stopped matching, or an entry was removed (then lower the floor deliberately, with the reason)")
    } else {
        Write-Output ("  {0,-24} {1,4} entries  agrees with its source (floor {2})" -f $e.Data, $entries, $floors[$e.Data])
    }
}

Write-Output ''
if ($failed.Count -eq 0) {
    Write-Output '=== CHECK: clean - every exported data file agrees with the VBA it was exported from ==='
    exit 0
}
Write-Output "=== CHECK: $($failed.Count) export problem(s) ==="
$failed | ForEach-Object { Write-Output "  $_" }
exit 1
