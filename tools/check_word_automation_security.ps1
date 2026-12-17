<#
check_word_automation_security.ps1 - SEC.13's, SEC.20's and SEC.24's mechanical pin.

SEC.13: Word's `Application.AutomationSecurity` default under automation is
`msoAutomationSecurityLow`, so a `Documents.Open` with no guard runs an
opened document's `AutoOpen`/`Document_Open` macro silently. Frazaro reads
Word documents on a live, one-click path (*Import Program File...* on both
the menu and the ribbon -> `EnglishIdeImport` -> `ImportFromPath` ->
`ReadWordFile`), so this is not a hypothetical surface.

SEC.20: Excel's is the same. A workbook opened by code opens at Excel's
`AutomationSecurity`, which starts at `msoAutomationSecurityLow`, so its
`Workbook_Open` runs with no prompt, whatever the Trust Center says of a
workbook a person opens by hand. So a program's one open is
`VlaOpenWorkbook`, which raises the setting first: to
`msoAutomationSecurityByUI` (2), so that the Trust Center answers for the
opened file as it would for a person opening it by hand, and a person's own
trusted macro workbooks still run their macros (the owner's ruling,
2026-11-24, over force-disable). SEC.8 gates where the PROGRAM came from; it
says nothing of the file the program opens, which is why this check's first
version was wrong to leave Excel's open to it.

SEC.24: that open is the runtime's, above the inject boundary, where SEC.20
built it in the interpreter as `VlaOpenAsByHand`. "Open workbook ..." is the
phrasebook's `open-workbook`, which calls it by name on both backends, so a
compiled program opens through the guard too, where it used to write Excel's
own `Workbooks.Open` into its module; and the interpreter's `open` member, a
raw `(. workbooks open p)`, hands it the receiver the program named. The
interpreter opens nothing itself, and stays in `$handed` below so that an
open written back into it is read as one.

WHY A STATIC SCAN AND NOT A TEST: the pure suite does no COM and cannot open
Word at all, and a host test cannot write a macro into a workbook without
VBA-project trust, so neither can watch a macro not run. That leaves this
property with no automated coverage whatsoever - a future edit to
`ReadWordFile` or `VlaOpenWorkbook`, or a SECOND opening site, would drop
the guard with nothing to notice. `SOP.1` is a filed roadmap item that adds
more Word intake, so this is a family of call sites, not one line forever.

WHAT IS CHECKED: every non-comment source line that opens a Word document or
an Excel workbook must sit in a procedure that ALSO sets `AutomationSecurity`
above its lowest setting ON THE SAME APPLICATION on a non-comment line
EARLIER in that same procedure. A Word document is read for its text and
nothing in it should run, so Word wants 3
(msoAutomationSecurityForceDisable); an Excel workbook may be the person's
own, so Excel wants 2 (msoAutomationSecurityByUI) or 3:
  * `<recv>.Documents.Open`              wants `<recv>.AutomationSecurity = 3`
  * `Workbooks.Open`, `Application.Workbooks.Open`
                                         want  `Application.AutomationSecurity = 2` or `= 3`
  * `<recv>.Workbooks.Open`              wants `<recv>.AutomationSecurity = 2` or `= 3`
  * in a module whose receivers are handed to it by a program (`$handed`
    below: the interpreter and the runtime), ANY `<recv>.Open` wants
    `Application.AutomationSecurity = 2` or `= 3`, since the receiver is
    whatever the program named.
Same-procedure and earlier-line are both deliberate: a guard set in a caller
can be bypassed by a second caller, and a guard set after the open is no
guard at all. The receiver is matched because a guard on one application
guards nothing on another: `Application.AutomationSecurity = 3` beside a
`wordApp.Documents.Open` passed this check's first version. A Word open
written with no receiver (inside a `With`) cannot be matched to a guard and
fails by name.

WHAT IS NOT CHECKED: that the guard's line is reached (it may stand under an
`If`, as `VlaOpenWorkbook`'s does so as never to loosen a stricter session),
that the prior value is restored afterwards (a correctness property, not a
security one - a missed restore leaves the application MORE restrictive,
never less; `TestOpenAsByHandHost` holds the open's restore, from each
setting, on the failure path and by each way a program reaches it),
`Workbooks.OpenText` and its kin (a text file holds no macro), and what the
COMPILED backend emits for a raw `(. workbooks open p)` form, which is
Excel's own call in the program's own module, behind VBA-project trust
(SEC.12's precondition) and filed open with SEC.30; the sentence no longer
compiles to that form (SEC.24).

SCANNED SET: every source file under src/, NOT just the shipped modules
`check_raise_ratchet.ps1` reads from `VLA_Build.bas`. A deliberate
difference: an unguarded open is worth catching in a dev-only or
not-yet-shipped module too, before it ever reaches the build list.

BASELINES, hand-maintained below in the reviewable shape of
check_raise_ratchet.ps1's `$ceilings`: `$baseline`, one entry per guarded
site, and `$excused`, one entry per open that stands without the guard, with
why. A new guarded site is not a failure by itself, but it is reported
loudly so that adding one stays a deliberate, reviewed act; an unguarded
site that is not excused fails.

NOT wired into VlaSelfTest, same reasoning F.12/F.14/AS.8 gave for the other
tools/check_*.ps1 scans: this is a version-close step a human runs, not a
per-run gate.

Usage:  pwsh -File tools/check_word_automation_security.ps1
Exit code: 0 if every open is guarded or excused; 1 if any is not.
#>

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$srcDir   = Join-Path $repoRoot 'src'

# --- Guarded sites, hand-maintained. "<Module>::<Procedure>". ---
# 2026-09-08, SEC.13: ReadWordFile, the only place Frazaro has ever opened a
# Word document; the guard landed with this baseline.
# 2026-11-24, SEC.20: VlaOpenAsByHand, the interpreter's one open of an
# Excel workbook, which DynamicCall's "open" member calls.
# 2026-12-11, SEC.24: that open moved to the runtime as VlaOpenWorkbook, the
# one open of both backends; the interpreter's entry left with it.
$baseline = @(
    'VLA_IDE::ReadWordFile'
    'VLA_Runtime::VlaOpenWorkbook'
)

# --- Excused sites: an open that stands without the guard, and why. ---
# 2026-11-24, SEC.20. The export's is SEC.23, open: guarding it wants a live
# check first. The tests' open workbooks the repository holds or the test
# has just written, on the maintainer's machine.
$excused = [ordered]@{
    'VLA_IDE::EnglishIdeExportSkeleton' =
        "SEC.23, open: the standalone export opens the copy of the host workbook Frazaro has just saved, to write the runtime and the program into it; behind VBA-project trust (SEC.12's precondition). Guarding it wants a live check that a project can be written into a workbook whose macros Excel has disabled."
    'VLA_Tests::VlaWriteAppearanceGolden' =
        'a golden''s writer reading back the workbook the core wrote into the repository'
    'VLA_Tests::VlaWriteLooksGolden' =
        'a golden''s writer reading a workbook the repository holds'
    'VLA_Tests::RulesBookOpen' =
        'a golden''s writer reading a workbook the repository holds'
    'VLA_Tests_Host::TestExportSkeleton' =
        'the export''s own host test, opening the copy it has just exported'
}

# --- Modules whose receivers a program hands them. ---
# The interpreter dispatches "open" on whatever object the program named, so
# in it every <recv>.Open is an open of a workbook until shown otherwise.
# SEC.24: it hands that object on to the runtime's VlaOpenWorkbook, whose
# open is written on the receiver it was given, so the runtime is read the
# same way; the interpreter stays listed, though it opens nothing now, so
# that an open written back into it is still read as one.
$handed = @('VLA_Interpreter', 'VLA_Runtime')

$procPattern = '^\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_][A-Za-z0-9_]*)'
$wordOpen    = 'Documents\s*\.\s*Open\b'
$wordRecv    = '(?<![\w.])(?<recv>[A-Za-z_]\w*)\s*\.\s*Documents\s*\.\s*Open\b'
$excelOpen   = '(?<![\w.])(?:(?<recv>[A-Za-z_]\w*)\s*\.\s*)?Workbooks\s*\.\s*Open\b'
$handedOpen  = '(?<![\w.])(?<recv>[A-Za-z_]\w*)\s*\.\s*Open\b'

# The guard a receiver wants: AutomationSecurity set, on that application, to
# one of the settings its kind of open allows.
function Get-GuardPattern([string]$receiver, [string]$settings) {
    return '(?<![\w.])' + [regex]::Escape($receiver) + '\s*\.\s*AutomationSecurity\s*=\s*(?:' + $settings + ')\b'
}
$wordSettings  = '3'      # force-disable: a document is read for its text
$excelSettings = '2|3'    # by-UI or force-disable: never the lowest

# A source line as code alone: its trailing comment cut and the inside of
# each string literal blanked, so that words in a comment or a message are
# neither an open nor a guard.
function Get-Code([string]$line) {
    $sb = New-Object System.Text.StringBuilder
    $inString = $false
    for ($k = 0; $k -lt $line.Length; $k++) {
        $c = $line[$k]
        if ($c -eq '"') {
            $inString = -not $inString
            [void]$sb.Append($c)
        } elseif ($inString) {
            [void]$sb.Append(' ')
        } elseif ($c -eq "'") {
            break
        } else {
            [void]$sb.Append($c)
        }
    }
    return $sb.ToString()
}

$files = Get-ChildItem -LiteralPath $srcDir -File |
         Where-Object { $_.Extension -in @('.bas', '.cls', '.frm') } |
         Sort-Object Name

$failed  = New-Object System.Collections.Generic.List[string]
$found   = New-Object System.Collections.Generic.List[string]
$guardedSites = New-Object System.Collections.Generic.List[string]
$excusedSeen  = New-Object System.Collections.Generic.List[string]

Write-Output '=== AutomationSecurity PIN: WORD (SEC.13) AND EXCEL (SEC.20, SEC.24) ==='
Write-Output "Source files scanned: $($files.Count) (every .bas/.cls/.frm under src/)"
Write-Output ''

foreach ($f in $files) {
    $module = [IO.Path]::GetFileNameWithoutExtension($f.Name)
    $lines  = [IO.File]::ReadAllText($f.FullName) -split "`r?`n"
    $code   = New-Object 'string[]' $lines.Count
    for ($i = 0; $i -lt $lines.Count; $i++) { $code[$i] = Get-Code $lines[$i] }

    $currentProc  = '(module level)'
    $procStartIdx = 0

    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = $code[$i]
        if ($line.Trim().Length -eq 0) { continue }

        $m = [regex]::Match($line, $procPattern)
        if ($m.Success) {
            $currentProc  = $m.Groups[1].Value
            $procStartIdx = $i
            continue
        }

        # What kind of open this line is, and the application it opens on.
        $kind = $null
        $receiver = $null
        $settings = $excelSettings
        if ($line -match $wordOpen) {
            $kind = 'Word'
            $settings = $wordSettings
            $rm = [regex]::Match($line, $wordRecv)
            if ($rm.Success) { $receiver = $rm.Groups['recv'].Value }
        } else {
            $em = [regex]::Match($line, $excelOpen)
            if ($em.Success) {
                $kind = 'Excel'
                $receiver = $em.Groups['recv'].Value
                if ($receiver.Length -eq 0) { $receiver = 'Application' }
            } elseif ($handed -contains $module) {
                $hm = [regex]::Match($line, $handedOpen)
                if ($hm.Success) {
                    $kind = 'Excel, handed'
                    $receiver = 'Application'
                }
            }
        }
        if (-not $kind) { continue }

        $site = "$module::$currentProc"
        $found.Add($site)
        $where = "src/$($f.Name):$($i + 1)"

        if (-not $receiver) {
            Write-Output ("  {0,-40} line {1,5}  {2,-13}  NO RECEIVER  FAIL" -f $site, ($i + 1), $kind)
            $failed.Add("$site ($where): a Word open with no receiver written out, so no guard can be matched to it")
            continue
        }

        # Guard must appear on a non-comment line earlier in THIS procedure.
        $guardPattern = Get-GuardPattern $receiver $settings
        $wants = ($settings -replace '\|', ' or ')
        $guarded = $false
        for ($j = $procStartIdx; $j -lt $i; $j++) {
            if ($code[$j] -match $guardPattern) { $guarded = $true; break }
        }

        if ($guarded) {
            $guardedSites.Add($site)
            $known = if ($baseline -contains $site) { 'known' } else { 'NEW SITE' }
            Write-Output ("  {0,-40} line {1,5}  {2,-13}  guarded    ({3})" -f $site, ($i + 1), $kind, $known)
        } elseif ($excused.Contains($site)) {
            $excusedSeen.Add($site)
            Write-Output ("  {0,-40} line {1,5}  {2,-13}  excused" -f $site, ($i + 1), $kind)
        } else {
            Write-Output ("  {0,-40} line {1,5}  {2,-13}  UNGUARDED  FAIL" -f $site, ($i + 1), $kind)
            $failed.Add("$site ($where): no '$receiver.AutomationSecurity = $wants' on an earlier line of the procedure")
        }
    }
}

if ($found.Count -eq 0) {
    Write-Output '  (no open of a Word document or an Excel workbook found anywhere under src/)'
}

$missing = $baseline | Where-Object { $guardedSites -notcontains $_ }
if ($missing) {
    Write-Output ''
    Write-Output '=== BASELINE ENTRIES WITH NO GUARDED SITE (removed, renamed, or the guard is gone) ==='
    $missing | ForEach-Object {
        Write-Output "  $_"
        $failed.Add("$_ : in `$baseline, and no guarded open stands there")
    }
}

$stale = $excused.Keys | Where-Object { $excusedSeen -notcontains $_ }
if ($stale) {
    Write-Output ''
    Write-Output '=== EXCUSED ENTRIES WITH NO UNGUARDED SITE (guarded now, removed or renamed - drop them from `$excused above) ==='
    $stale | ForEach-Object { Write-Output "  $_" }
}

$newSites = $guardedSites | Where-Object { $baseline -notcontains $_ } | Select-Object -Unique
if ($newSites) {
    Write-Output ''
    Write-Output '=== NEW GUARDED SITE(S) NOT IN THE BASELINE ==='
    $newSites | ForEach-Object { Write-Output "  $_" }
    Write-Output 'Guarded or not, adding a site that opens a document or a workbook is a reviewable act: add it to `$baseline above and say why in the commit message.'
}

if ($excusedSeen.Count -gt 0) {
    Write-Output ''
    Write-Output '=== EXCUSED, AND WHY ==='
    $excusedSeen | Select-Object -Unique | ForEach-Object { Write-Output ("  {0}: {1}" -f $_, $excused[$_]) }
}

Write-Output ''
if ($failed.Count -eq 0) {
    Write-Output "=== CHECK: clean - $($guardedSites.Count) open(s) raise AutomationSecurity on their own application first, $($excusedSeen.Count) excused ==="
} else {
    Write-Output "=== CHECK: $($failed.Count) failure(s) ==="
    $failed | ForEach-Object { Write-Output "  $_" }
    Write-Output 'Set "<the application>.AutomationSecurity" on a line before the open, inside the same procedure, and give it back afterwards: to 3 (msoAutomationSecurityForceDisable) for a Word document, and to 2 (msoAutomationSecurityByUI, the Trust Center''s own answer) or 3 for an Excel workbook - the literals, since Office''s object library is not a checked reference. Without it the application''s automation default is msoAutomationSecurityLow and the opened file''s AutoOpen, Document_Open or Workbook_Open macro runs silently. A program opens a workbook through VLA_Runtime.VlaOpenWorkbook alone. See SEC.13, SEC.20 and SEC.24 in docs/BETA_REARVIEW.md.'
}
exit ([Math]::Min($failed.Count, 1))
