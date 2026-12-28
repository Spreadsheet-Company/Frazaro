<#
spellings_kept.ps1 - SD-4 held at a release: a shipped spelling keeps its
meaning.

A sentence the last release read is read the same way by this one. The
proofs hold the sentences somebody wrote down; this asks the rest, every
sentence the last release's phrasebooks could be asked: each shape of each
rule made a sentence, and each proof's. A sentence that writes other VLA
now is `changed`, and one that is refused now is `lost`. Either fails. A
sentence another rule reads to the same VLA has `moved`, and one that was
refused and is read now is `gained`; neither had a meaning to lose.

What is compared. The books are the distro manifests' (distros/*/distro.vla,
as the last release's tag holds them): each distro's phrasebook alone, and
its overlay and each dialect over that phrasebook, as `frazaro prove
<folder>` proves them. A chain is compared whole, the tag's base under the
tag's book and this tree's base under this tree's, since a rule put into a
base can take a sentence a dialect read. Each file is taken out of the tag
as a checkout would write it, and the built door compares
(frazaro diff-phrasebook ... --kept), in one way or two:

  by its phrasebook   the tag's chain and this tree's, both read by the door
                      as it is built now. This sees what an edit to a
                      phrasebook did. It cannot see what a change to the
                      engine did, since one engine reads both sides.
  by its readings     where the tag holds <book>_readings.txt beside a book
                      (scripts/polyglotta/english_readings.txt, which the
                      add-in writes: ? VlaWriteReadingsGolden()), every
                      sentence recorded there, with what was read then, is
                      asked of this tree's chain. This sees an engine's
                      change too. A release can be held to the readings of
                      the one before it from the first tag that holds the
                      file.

The corpus. The program a release ships, scripts/instructions.txt, is asked
too, where the tag holds it with the translation recorded beside it
(scripts/instructions_golden.vla), in two ways of its own:

  by its translation  the tag's program translated by the built door under
                      this tree's prelude and English phrasebook (frazaro
                      translate-vla, the treaty's first oracle asked across
                      a release), and held row for row to the translation
                      the tag recorded, the macro definitions apart. A row
                      that differs is given under the sentence it stands
                      under, as the release wrote it and as it is written
                      now. This sees a change to the engine at the first
                      release that makes one, and it asks whole programs,
                      where the two ways above ask a sentence alone.
  by its lines        every line of the tag's program that says something
                      is in this tree's still. The corpus only grows: CO.2
                      was filed for a sentence that has ever appeared in a
                      shipped instructions.txt, and while no line leaves,
                      the last release's program holds every one of them.

The macros the tag's translation carried are held to this tree's by name,
their docstrings apart. One written again, one new and one defined no
longer are each named in a note, and none of them fails.

The program compiled. A row is the VLA a sentence writes before its macros
expand, so a macro written again changes no row. Where the tag also holds
the program compiled (scripts/instructions_golden.vba), the door compiles
the tag's program under this tree's prelude and phrasebook (frazaro
translate-vba), and a note shows the lines of the tag's that are gone and
the lines that are new, each text once with how often, the tags the emitter
ends a line on apart (' vla:N src:M say where a line came from). It is
shown and never judged: a release may mend what its sentences compile to,
and the note is where the owner sees that it did.

The changes that are meant. A release may change what a sentence means on
purpose, and may retire a spelling (CO.1). Such a change is written down,
in scripts/spellings_changed.txt, under the release it is a change from and
under its reason, as the very rows this script prints, pasted as printed
(tools\spellings_lib.ps1 has the file's shape, and -AllRows prints every
row where twelve are shown). A row a comparison finds that the file holds
is no failure: it is said after the comparisons, under its reason, and
counted in the verdict. A line of the program written there as gone is
taken out of the tag's program before it is translated, and its step out
of the tag's translation, every later step then said by its line. Nothing
else is excused, and the file is held to what was found: a row it accepts
that no comparison found fails as a sentence changed does, so the file
says what changed and nothing more. Only the rows under the release
compared count; the sections of releases past stay as their record.

What it does not see. What a macro written again does, where the tag holds
no program compiled: the macro is named, and the sentences that call it
are the owner's to weigh. A macro of the prelude's, which no translation
carries: a note says where the prelude is not the tag's. A sentence whose
reading turns on a slot's value that no shape, no proof and no line of the
corpus tried. And, for a book with no readings at the tag, an engine's
change to a sentence the corpus does not say; a note names those books.

It needs the built door, and a door it finds that is older than a source of
the three crates is refused by name: cargo build -p frazaro. It writes
nothing in the repository: the tag's files go to a temporary folder, which
is removed at the end unless -Keep was given.

tools\release.ps1 runs it as its tenth check. It is no check_*.ps1: it
needs the door and a release's tag, and a release is where it is owed. The
one of its ways that needs neither, the lines, is held on every push by
tools\check_corpus_grows.ps1, which calls the same rule.

Exit 0 every sentence kept, or changed only as the file of changes says; 1
a sentence changed or lost, a row of the corpus translated otherwise, a
line of the corpus gone, a book the last release shipped gone, or a row of
the file of changes that no comparison found; 2 it could not be checked,
the file of changes unreadable among the reasons. The verdict is the last
line.

-Control proves it can fail: a scratch repository with a distro and a corpus
of its own, tagged, then changed in each way this script exists to catch,
and the script run over each; and a file of changes made as a person makes
one, of the rows a run printed, then broken in each way it can be wrong.

Usage:  powershell -File tools\spellings_kept.ps1
        powershell -File tools\spellings_kept.ps1 -Since v0.15.0
        powershell -File tools\spellings_kept.ps1 -Door C:\path\to\frazaro.exe
        powershell -File tools\spellings_kept.ps1 -Keep
        powershell -File tools\spellings_kept.ps1 -AllRows
        powershell -File tools\spellings_kept.ps1 -Control
#>
param(
    # The release to hold this tree to: a tag. With none, the last tag of a
    # release that HEAD descends from.
    [string]$Since = '',
    # The door to ask. With none, the newer of target\debug\frazaro.exe and
    # target\release\frazaro.exe, which must be newer than its sources.
    [string]$Door = '',
    # The repository. With none, the one this script is in.
    [string]$Root = '',
    # Keep the tag's files, and print the command that shows every row.
    [switch]$Keep,
    # Print every row of a comparison that is not kept, where twelve are
    # shown and the rest counted: the rows scripts\spellings_changed.txt is
    # made of.
    [switch]$AllRows,
    [switch]$Control
)

$ErrorActionPreference = 'Stop'
if ($Root -eq '') { $Root = Split-Path -Parent $PSScriptRoot }
$Root = (Resolve-Path -LiteralPath $Root).Path
$utf8 = New-Object System.Text.UTF8Encoding($false)
$exeSuffix = if ($env:OS -eq 'Windows_NT') { '.exe' } else { '' }

# A program run, the lines of a program and the file of the changes that are
# meant: what this script and tools\check_corpus_grows.ps1 share.
. (Join-Path $PSScriptRoot 'spellings_lib.ps1')

# How many rows of one comparison are shown; the rest are counted.
$rowsShown = if ($AllRows) { [int]::MaxValue } else { 12 }

# The file of the changes that are meant.
$changed = 'scripts/spellings_changed.txt'

# The files the door is built from.
$doorSources = @('vla-lang/src', 'vla-lang/data', 'vla-lang/Cargo.toml', 'core/src', 'core/data', 'core/Cargo.toml', 'cli/src', 'cli/data', 'cli/Cargo.toml', 'Cargo.toml', 'Cargo.lock')

function Invoke-Git([string[]]$words, [string]$saveTo) {
    return Invoke-Tool 'git' (@('-C', $Root) + $words) $saveTo
}

# --- the door ------------------------------------------------------------------

# The newest door built under the root, or ''.
function Find-Door() {
    $found = @(@('target/debug', 'target/release') | ForEach-Object { Join-Path $Root "$_/frazaro$exeSuffix" } | Where-Object { Test-Path -LiteralPath $_ } | ForEach-Object { Get-Item -LiteralPath $_ } | Sort-Object LastWriteTimeUtc -Descending)
    if ($found.Count -eq 0) { return '' }
    return $found[0].FullName
}

# The newest of the door's sources where it is newer than the door, its path
# from the root; else ''.
function Get-StaleSource([string]$exe) {
    $built = (Get-Item -LiteralPath $exe).LastWriteTimeUtc
    $newest = $null
    foreach ($source in $doorSources) {
        $path = Join-Path $Root $source
        if (-not (Test-Path -LiteralPath $path)) { continue }
        foreach ($file in @(Get-ChildItem -LiteralPath $path -Recurse -File -ErrorAction SilentlyContinue)) {
            if ($null -eq $newest -or $file.LastWriteTimeUtc -gt $newest.LastWriteTimeUtc) { $newest = $file }
        }
    }
    if ($null -ne $newest -and $newest.LastWriteTimeUtc -gt $built) { return $newest.FullName.Substring($Root.Length).TrimStart('\', '/').Replace('\', '/') }
    return ''
}

# The door to ask, or why there is none: @{ Door; Why }.
function Resolve-Door() {
    if ($Door -ne '') {
        if (Test-Path -LiteralPath $Door) { return @{ Door = (Resolve-Path -LiteralPath $Door).Path; Why = '' } }
        return @{ Door = ''; Why = "no door at $Door" }
    }
    $found = Find-Door
    if ($found -eq '') { return @{ Door = ''; Why = "no built door at target\debug\frazaro$exeSuffix or target\release\frazaro$exeSuffix - run: cargo build -p frazaro" } }
    $stale = Get-StaleSource $found
    if ($stale -ne '') { return @{ Door = ''; Why = "the door at $($found.Substring($Root.Length).TrimStart('\', '/')) is older than $stale, so it is not this tree's - run: cargo build -p frazaro" } }
    return @{ Door = $found; Why = '' }
}

# --- the manifests -------------------------------------------------------------

# A path a manifest writes, from its distro's folder with forward slashes, as
# a path from the root; '' where it leaves the root.
function Get-RootPath([string]$folder, [string]$written) {
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($part in (($folder + '/' + $written) -split '[\\/]')) {
        if ($part -eq '' -or $part -eq '.') { continue }
        if ($part -eq '..') {
            if ($parts.Count -eq 0) { return '' }
            $parts.RemoveAt($parts.Count - 1)
            continue
        }
        $parts.Add($part)
    }
    return ($parts.ToArray() -join '/')
}

# A manifest's books: its prelude, its phrasebook, and its overlay and
# dialects in the order written. One directive a line, the shape
# tools\check_distro.ps1 holds every manifest to.
function Read-Manifest([string]$folder, [string]$text) {
    $manifest = @{ Folder = $folder; Prelude = ''; Base = $null; Others = (New-Object System.Collections.ArrayList) }
    foreach ($line in (Get-Lines $text)) {
        if ($line -match '^\s*\(prelude\s+"([^"]+)"\)') { $manifest.Prelude = Get-RootPath $folder $Matches[1]; continue }
        if ($line -match '^\s*\((phrasebook|overlay|dialect)\s+"([^"]+)"\s+"([^"]+)"\)') {
            $book = @{ Role = $Matches[1]; Name = $Matches[2]; Path = (Get-RootPath $folder $Matches[3]) }
            if ($book.Role -eq 'phrasebook') { $manifest.Base = $book } else { $null = $manifest.Others.Add($book) }
        }
    }
    return $manifest
}

# --- the control ---------------------------------------------------------------

if ($Control) {
    Write-Output '=== CONTROL: a scratch repository tagged, then changed in each way the script exists to catch ==='
    $asked = Resolve-Door
    if ($asked.Door -eq '') {
        Write-Output "  $($asked.Why)"
        Write-Output '=== CONTROL NOT RUN: there is no door to ask ==='
        exit 2
    }
    $shell = (Get-Process -Id $PID).Path
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ("frazaro_spellings_control_{0}_{1}" -f $PID, [DateTime]::UtcNow.Ticks)
    $null = New-Item -ItemType Directory -Force -Path $scratch
    $wrong = New-Object System.Collections.Generic.List[string]
    try {
        # A file of the scratch repository, written as a checkout writes a
        # text there, its lines ended CR LF.
        function Write-Scratch([string]$path, [string]$text) {
            $to = Join-Path $scratch $path
            $null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $to)
            [System.IO.File]::WriteAllText($to, (($text -replace "`r`n", "`n") -replace "`n", "`r`n"), $utf8)
        }
        function Invoke-ScratchGit([string[]]$words) {
            $ran = Invoke-Tool 'git' (@('-C', $scratch, '-c', 'user.name=control', '-c', 'user.email=control@example.invalid', '-c', 'commit.gpgsign=false', '-c', 'tag.gpgSign=false') + $words) ''
            if ($ran.ExitCode -ne 0) { throw "git $($words -join ' ') exited $($ran.ExitCode): $($ran.Err)" }
        }
        function Save-Scratch([string]$tag) {
            Invoke-ScratchGit @('add', '-A')
            Invoke-ScratchGit @('commit', '-q', '-m', $tag)
            Invoke-ScratchGit @('tag', $tag)
        }
        # One run of this script over the scratch repository: what it must
        # exit with, a line it must print and one it must not.
        function Test-Run([string]$name, [string[]]$words, [int]$exit, [string[]]$must, [string]$never) {
            $ran = Invoke-Tool $shell (@('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath, '-Root', $scratch) + $words) ''
            $lines = Get-Lines $ran.Out
            $said = New-Object System.Collections.Generic.List[string]
            if ($ran.ExitCode -ne $exit) { $said.Add("exit $($ran.ExitCode), not $exit") }
            foreach ($want in $must) {
                if (@($lines | Where-Object { $_.Contains($want) }).Count -eq 0) { $said.Add("no line says: $want") }
            }
            if ($never -ne '' -and @($lines | Where-Object { $_.Contains($never) }).Count -gt 0) { $said.Add("a line says: $never") }
            $last = if ($lines.Count -gt 0) { $lines[$lines.Count - 1] } else { '' }
            if (-not $last.StartsWith('=== SPELLINGS ')) { $said.Add("the last line is no verdict: $last") }
            if ($said.Count -eq 0) { Write-Output "  ok    $name" }
            else {
                Write-Output "  WRONG $name - $($said -join '; ')"
                foreach ($line in $lines) { Write-Output "          | $line" }
                if ($ran.Err.Trim() -ne '') { Write-Output "          ! $($ran.Err.Trim())" }
                $wrong.Add($name)
            }
        }

        $base = '(english-vla "zap [cell] {r:cell}" (debug-print (range {r})))'
        $dialect = '(english-vla "zappe {r:cell}" (debug-print (range {r})))'
        $manifest = "(distro `"house`"`n  (prelude `"../../books/prelude.vla`")`n  (phrasebook `"base`" `"../../books/base.vla`")`n  (dialect `"dialect`" `"../../books/dialect.vla`"))"
        $kept = "(asked `"zap cell a1.`" (read `"zap [cell] {r:cell}`" (debug-print (range `"a1`"))))`n(asked `"zap a1.`" (read `"zap [cell] {r:cell}`" (debug-print (range `"a1`"))))`n(asked `"Zap everything.`" (refused english-parse-error))"

        $null = Invoke-Tool 'git' @('-C', $scratch, 'init', '-q') ''
        Write-Scratch '.gitattributes' "* text=auto`n*.vla text eol=crlf`n*.txt text eol=crlf"
        Write-Scratch 'books/prelude.vla' ([System.IO.File]::ReadAllText((Join-Path $Root 'scripts/prelude.vla')))
        Write-Scratch 'books/base.vla' $base
        Write-Scratch 'books/dialect.vla' $dialect
        Write-Scratch 'distros/house/distro.vla' $manifest
        Save-Scratch 'v0.1.0'
        # The readings as the reference would have written them, then two
        # later releases whose file says otherwise: one that another engine
        # wrote, and one that is no file of readings.
        Write-Scratch 'books/base_readings.txt' $kept
        Save-Scratch 'v0.2.0'
        Write-Scratch 'books/base_readings.txt' ($kept -replace 'debug-print \(range "a1"\)\)\)\)\n\(asked "zap a1', "msgbox (range `"a1`"))))`n(asked `"zap a1")
        Save-Scratch 'v0.3.0'
        Write-Scratch 'books/base_readings.txt' ($kept + "`n(asked `"zap b2.`" (raised 5 `"Invalid procedure call or argument`"))")
        Save-Scratch 'v0.4.0'

        $asking = @('-Door', $asked.Door)
        Test-Run 'the tree as its release left it is kept' ($asking + @('-Since', 'v0.1.0')) 0 @('base, by its phrasebook at v0.1.0: KEPT', 'dialect over base, by its phrasebook at v0.1.0: KEPT', 'holds no readings of base or dialect over base', 'v0.1.0 holds no scripts/instructions.txt with its translation', '=== SPELLINGS KEPT since v0.1.0: 2 comparisons') 'NOT KEPT'
        Test-Run 'with no release named, the last one is found' $asking 2 @('by its readings at v0.4.0', 'is no reading', '=== SPELLINGS NOT CHECKED since v0.4.0') ''

        Write-Scratch 'books/base.vla' '(english-vla "zap [cell] {r:cell}" (msgbox (range {r})))'
        Test-Run 'a template written again is changed, and is one problem though the dialect stands over it' ($asking + @('-Since', 'v0.1.0')) 1 @('base, by its phrasebook at v0.1.0: NOT KEPT (', 'changed 4, lost 0', '(changed "zap a1." (read "zap [cell] {r:cell}" (debug-print (range "a1"))) (read "zap [cell] {r:cell}" (msgbox (range "a1"))))', 'dialect over base, by its phrasebook at v0.1.0: NOT KEPT, by the 4 given above and none of its own', '=== SPELLINGS NOT KEPT since v0.1.0: 1 problem(s)') ''

        Write-Scratch 'books/base.vla' '(english-vla "zap cell {r:cell}" (debug-print (range {r})))'
        Test-Run 'a rule narrowed loses what it read' ($asking + @('-Since', 'v0.1.0')) 1 @('base, by its phrasebook at v0.1.0: NOT KEPT', 'changed 0, lost 2', '(lost "zap a1." ', '=== SPELLINGS NOT KEPT since v0.1.0') ''

        Write-Scratch 'books/base.vla' ($base + "`n" + '(english-vla "wipe {r:cell}" (msgbox (range {r})))')
        Test-Run 'a rule added is gained, and kept' ($asking + @('-Since', 'v0.1.0')) 0 @('base, by its phrasebook at v0.1.0: KEPT', 'gained 2', '=== SPELLINGS KEPT since v0.1.0') 'NOT KEPT'

        # The reason a chain is compared whole: the base alone keeps every
        # sentence, and its new rule, which reads a range, stands before the
        # dialect's and takes the cell the dialect read.
        Write-Scratch 'books/base.vla' ($base + "`n" + '(english-vla "zappe [range] {r:range}" (msgbox (range {r})))')
        Test-Run 'a rule put into the base takes a sentence of the dialect' ($asking + @('-Since', 'v0.1.0')) 1 @('base, by its phrasebook at v0.1.0: KEPT', 'dialect over base, by its phrasebook at v0.1.0: NOT KEPT', 'changed 2, lost 0', '(changed "zappe a1." (read "zappe {r:cell}" (debug-print (range "a1"))) (read "zappe [range] {r:range}" (msgbox (range "a1"))))', '=== SPELLINGS NOT KEPT since v0.1.0') ''
        # A rule of the dialect's own shape put into the base: the dialect
        # no longer loads over it, which the loader says.
        Write-Scratch 'books/base.vla' ($base + "`n" + '(english-vla "zappe [now] {r:cell}" (msgbox (range {r})))')
        Test-Run 'a chain that does not load is not checked, in the loader''s words' ($asking + @('-Since', 'v0.1.0')) 2 @('base, by its phrasebook at v0.1.0: KEPT', 'dialect over base, by its phrasebook at v0.1.0: NOT CHECKED', 'duplicates', '=== SPELLINGS NOT CHECKED since v0.1.0') ''
        Write-Scratch 'books/base.vla' $base

        Write-Scratch 'distros/house/distro.vla' ($manifest -replace '\n  \(dialect [^\n]*\)\)$', ')')
        Test-Run 'a book the release shipped and no manifest names is lost whole' ($asking + @('-Since', 'v0.1.0')) 1 @('base, by its phrasebook at v0.1.0: KEPT', 'the book dialect', '=== SPELLINGS NOT KEPT since v0.1.0') ''
        Write-Scratch 'distros/house/distro.vla' $manifest

        Test-Run 'the readings the release recorded are kept' ($asking + @('-Since', 'v0.2.0')) 0 @('base, by its phrasebook at v0.2.0: KEPT', 'base, by its readings at v0.2.0: KEPT (asked 3;', 'holds no readings of dialect over base', '=== SPELLINGS KEPT since v0.2.0: 3 comparisons') 'NOT KEPT'
        Test-Run 'readings another engine wrote are not kept, the phrasebook unchanged' ($asking + @('-Since', 'v0.3.0')) 1 @('base, by its phrasebook at v0.3.0: KEPT', 'base, by its readings at v0.3.0: NOT KEPT (asked 3; changed 1, lost 0', '(changed "zap cell a1." (read "zap [cell] {r:cell}" (msgbox (range "a1"))) (read "zap [cell] {r:cell}" (debug-print (range "a1"))))', '=== SPELLINGS NOT KEPT since v0.3.0') ''
        Test-Run 'a file that is no readings is not checked' ($asking + @('-Since', 'v0.4.0')) 2 @('line 4 is no reading', '=== SPELLINGS NOT CHECKED since v0.4.0') ''

        # The corpus: a program shipped with the translation recorded beside
        # it, which the door writes here as the reference wrote the
        # release's, under a phrasebook of the treaty's name. The readings
        # are put back first, so that v0.5.0 holds none that cannot be read.
        $house = "(defmacro (stamp-it place) `"stamp a place`" (msgbox place))`n(defmacro (spare-it place) (msgbox place))`n(english-vla `"zap [cell] {r:cell}`" (debug-print (range {r})))`n(english-vla `"stamp [cell] {r:cell}`" (stamp-it (range {r})))"
        $sentences = "# what the house ships`nZap cell A1.`nStamp cell B2.`n`nSet total to 5."
        Write-Scratch 'books/base_readings.txt' $kept
        Write-Scratch 'scripts/prelude.vla' ([System.IO.File]::ReadAllText((Join-Path $Root 'scripts/prelude.vla')))
        Write-Scratch 'scripts/polyglotta/english.vla' $house
        Write-Scratch 'scripts/instructions.txt' $sentences
        $written = Invoke-Tool $asked.Door @('translate-vla', (Join-Path $scratch 'scripts/instructions.txt'), '--prelude', (Join-Path $scratch 'scripts/prelude.vla'), '--phrasebook', (Join-Path $scratch 'scripts/polyglotta/english.vla')) ''
        if ($written.ExitCode -ne 0) { throw "the door did not translate the control's program: $($written.Err.Trim())" }
        Write-Scratch 'scripts/instructions_golden.vla' ("; GENERATED by the control, as the reference stamps what it writes`n" + $written.Out)
        $compiled = Invoke-Tool $asked.Door @('translate-vba', (Join-Path $scratch 'scripts/instructions.txt'), '--prelude', (Join-Path $scratch 'scripts/prelude.vla'), '--phrasebook', (Join-Path $scratch 'scripts/polyglotta/english.vla')) ''
        if ($compiled.ExitCode -ne 0) { throw "the door did not compile the control's program: $($compiled.Err.Trim())" }
        Write-Scratch 'scripts/instructions_golden.vba' $compiled.Out
        Save-Scratch 'v0.5.0'
        $corpus = $asking + @('-Since', 'v0.5.0')
        Test-Run 'the corpus as its release left it is kept' $corpus 0 @('base, by its readings at v0.5.0: KEPT', 'instructions.txt, by its translation at v0.5.0: KEPT (', 'instructions.txt, by its lines at v0.5.0: KEPT (3 lines', 'compiled to VBA, the program v0.5.0 shipped is line for line what v0.5.0 recorded (', '=== SPELLINGS KEPT since v0.5.0: 5 comparisons') 'NOT KEPT'

        Write-Scratch 'scripts/polyglotta/english.vla' ($house.Replace('debug-print', 'msgbox').Replace("(defmacro (spare-it place) (msgbox place))`n", ''))
        Test-Run 'a sentence of the corpus translated otherwise is not kept, under its own words' $corpus 1 @('instructions.txt, by its translation at v0.5.0: NOT KEPT (1 of the release''s', 'at "Zap cell A1. [line 2]"', 'then: (debug-print (range "a1")))', 'now:  (msgbox (range "a1")))', '1 macro v0.5.0 defined is defined no longer (spare-it)', 'instructions.txt, by its lines at v0.5.0: KEPT', '=== SPELLINGS NOT KEPT since v0.5.0: 1 problem(s)') ''

        Write-Scratch 'scripts/polyglotta/english.vla' ($house.Replace('"stamp a place" (msgbox place)', '"stamp a place" (debug-print place)') + "`n(defmacro (wipe-it place) (msgbox place))")
        Write-Scratch 'scripts/instructions.txt' ($sentences + "`nZap cell C3.")
        Test-Run 'a macro written again is named and what it compiles to is shown, failing nothing, and the corpus may grow' $corpus 0 @('instructions.txt, by its translation at v0.5.0: KEPT (', '1 macro is written again since v0.5.0 (stamp-it)', 'what it compiles to is the next note', 'compiled to VBA, the program v0.5.0 shipped has 1 of the 43 lines v0.5.0 recorded gone and 1 new', 'gone, once: Call msgbox(range("b2"))', 'new, once: Debug.Print range("b2")', '1 macro is new since v0.5.0 (wipe-it)', 'each still in scripts/instructions.txt, which holds 1 more', '=== SPELLINGS KEPT since v0.5.0: 5 comparisons') 'NOT KEPT'
        Write-Scratch 'scripts/instructions.txt' $sentences

        Write-Scratch 'scripts/polyglotta/english.vla' ($house.Replace("`n" + '(english-vla "stamp [cell] {r:cell}" (stamp-it (range {r})))', ''))
        Test-Run 'a sentence of the corpus read no longer is not kept, in the door''s words' $corpus 1 @('instructions.txt, by its translation at v0.5.0: NOT KEPT - the release''s program is translated no longer', '(line 3)', '=== SPELLINGS NOT KEPT since v0.5.0: 1 problem(s)') ''

        # A docstring is words for a person: the macro is not written again.
        Write-Scratch 'scripts/polyglotta/english.vla' ($house.Replace('"stamp a place"', '"stamp the place named"'))
        Write-Scratch 'scripts/instructions.txt' ($sentences.Replace("Stamp cell B2.`n", ''))
        Test-Run 'a line gone from the corpus is not kept, though every row is written as it was' $corpus 1 @('instructions.txt, by its translation at v0.5.0: KEPT (', 'instructions.txt, by its lines at v0.5.0: NOT KEPT (1 of the release''s 3 lines gone', 'line 3: Stamp cell B2.', '=== SPELLINGS NOT KEPT since v0.5.0: 1 problem(s)') 'written again'
        Write-Scratch 'scripts/instructions.txt' $sentences

        Write-Scratch 'scripts/polyglotta/english.vla' ($house + "`n" + '(english-vla "zap [cell] {r:cell}" (msgbox (range {r})))')
        Test-Run 'a phrasebook that does not load leaves the corpus not checked, in the loader''s words' $corpus 2 @('instructions.txt, by its translation at v0.5.0: NOT CHECKED - scripts/polyglotta/english.vla does not load', 'duplicates', 'instructions.txt, by its lines at v0.5.0: KEPT', '=== SPELLINGS NOT CHECKED since v0.5.0') ''
        Write-Scratch 'scripts/polyglotta/english.vla' $house

        # The changes that are meant. Everything changes at once: a template
        # of the base book and the same template of the house's phrasebook,
        # and a rule of the house's taken out with its line of the program,
        # as a spelling retired would be. The file is then made as a person
        # makes it, of the rows a run printed, pasted as printed.
        function Get-Rows([string[]]$words) {
            $ran = Invoke-Tool $shell (@('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath, '-Root', $scratch, '-AllRows') + $words) ''
            $rows = New-Object System.Collections.Generic.List[string]
            foreach ($line in (Get-Lines $ran.Out)) {
                $said = $line.Trim()
                # The comparisons end where what is accepted, the notes or
                # the problems begin.
                if ($said -eq '' -or $said.StartsWith('accepted since ') -or $said.StartsWith('note: ')) { break }
                if ($said.StartsWith('(changed ') -or $said.StartsWith('(lost ') -or $said.StartsWith('at ') -or $said.StartsWith('then:') -or $said.StartsWith('now:') -or $said -cmatch '^line \d+: ') { $rows.Add($line) }
            }
            return ,$rows
        }
        $why = "# what the house changed on purpose`n`nsince v0.5.0`nbecause The house says so.`n"
        Write-Scratch 'books/base.vla' '(english-vla "zap [cell] {r:cell}" (msgbox (range {r})))'
        Write-Scratch 'scripts/polyglotta/english.vla' ($house.Replace('debug-print', 'msgbox').Replace("`n" + '(english-vla "stamp [cell] {r:cell}" (stamp-it (range {r})))', ''))
        Write-Scratch 'scripts/instructions.txt' ($sentences.Replace("Stamp cell B2.`n", ''))
        Test-Run 'changes that are written nowhere are not kept, each in its own way' $corpus 1 @('base, by its phrasebook at v0.5.0: NOT KEPT (', 'instructions.txt, by its translation at v0.5.0: NOT KEPT - the release''s program is translated no longer', 'instructions.txt, by its lines at v0.5.0: NOT KEPT (1 of the release''s 3 lines gone', '=== SPELLINGS NOT KEPT since v0.5.0: 3 problem(s)') 'accepted'
        $first = Get-Rows $corpus
        Write-Scratch $changed ($why + ($first.ToArray() -join "`n"))
        # The line gone on purpose is out of the release's program now, so it
        # is translated, and the step after the one taken out is held though
        # its number is another.
        Test-Run 'a line gone on purpose is left out of the program, and the steps after it are still held' $corpus 1 @('base, by its phrasebook at v0.5.0: KEPT (', 'each changed or lost is accepted', 'instructions.txt, by its lines at v0.5.0: KEPT (3 lines; 1 gone and accepted', 'instructions.txt, by its translation at v0.5.0: NOT KEPT (1 of the release''s 23 rows gone, 1 new; the 1 line gone on purpose left out)', 'at "Zap cell A1. [line 2]"', 'then: (debug-print (range "a1")))', 'now:  (msgbox (range "a1")))', '=== SPELLINGS NOT KEPT since v0.5.0: 1 problem(s)') ''
        $second = Get-Rows $corpus
        $meant = $why + ($first.ToArray() -join "`n") + "`n" + ($second.ToArray() -join "`n")
        Write-Scratch $changed $meant
        Test-Run 'the rows a run printed, pasted under a reason, are accepted and said' $corpus 0 @('instructions.txt, by its translation at v0.5.0: KEPT (23 rows of 2 steps, the 1 line gone on purpose left out; 1 gone and 1 new, each accepted)', 'accepted since v0.5.0, by scripts/spellings_changed.txt:', 'because The house says so.', 'at "Zap cell A1. [line 2]", then: (debug-print (range "a1")))', 'compiled to VBA, the program v0.5.0 shipped, the 1 line gone on purpose left out, has 9 of the 43 lines', '=== SPELLINGS KEPT since v0.5.0: 5 comparisons, 7 rows accepted as changed on purpose, and no other sentence') 'holds rows under other releases'

        Write-Scratch $changed ($meant + "`n" + '(lost "zap nothing." (read "zap [cell] {r:cell}" (debug-print (range "nothing"))) (refused english-parse-error))')
        Test-Run 'a row accepted that no comparison found is a problem of its own' $corpus 1 @('NOT KEPT: scripts/spellings_changed.txt, line 13 accepts a change that is not there: (lost "zap nothing."', '=== SPELLINGS NOT KEPT since v0.5.0: 1 problem(s)') ''
        Write-Scratch $changed ($why + (@($first.ToArray() | Where-Object { $_.Trim() -cnotmatch '^line \d+: ' }) -join "`n") + "`n" + ($second.ToArray() -join "`n"))
        # The program is translated no longer, so its rows were compared
        # nowhere: the two rows of them the file accepts are not called
        # unfound, and the problems are the two that are there.
        Test-Run 'a row taken out of the file is not kept again, and rows that could not be compared are not called unfound' $corpus 1 @('instructions.txt, by its lines at v0.5.0: NOT KEPT (1 of the release''s 3 lines gone', 'line 3: Stamp cell B2.', '1 of the lines the release shipped is in scripts/instructions.txt no longer', '=== SPELLINGS NOT KEPT since v0.5.0: 2 problem(s)') 'accepts a change that is not there'
        $like = $why + ($first.ToArray() -join "`n") + "`nat any place, 1 time`n  then: (debug-print <any>)`n  now:  (msgbox (range <any>)))"
        Write-Scratch $changed $like
        Test-Run 'a row at any place is accepted as often as the file says' $corpus 0 @('at any place, 1 time, then: (debug-print <any>)', '7 rows accepted as changed on purpose') 'NOT KEPT'
        Write-Scratch $changed ($like.Replace('at any place, 1 time', 'at any place, 2 times'))
        Test-Run 'a row at any place found another number of times is a problem' $corpus 1 @('accepts a row 2 times and it was found once', '=== SPELLINGS NOT KEPT since v0.5.0: 2 problem(s)') ''
        Write-Scratch $changed ($meant.Replace('since v0.5.0', 'since v0.4.0'))
        Test-Run 'rows under another release accept nothing of this one' $corpus 1 @('holds rows under other releases, which are no part of this comparison: v0.4.0 (7)', 'base, by its phrasebook at v0.5.0: NOT KEPT (', '=== SPELLINGS NOT KEPT since v0.5.0') 'accepted since'
        Write-Scratch $changed ($meant.Replace("because The house says so.`n", ''))
        Test-Run 'a row with no reason is not checked, by its line' $corpus 2 @('scripts/spellings_changed.txt, line 4: a row with no reason', '=== SPELLINGS NOT CHECKED since v0.5.0') 'KEPT ('
        Remove-Item -LiteralPath (Join-Path $scratch $changed)
        Write-Scratch 'books/base.vla' $base
        Write-Scratch 'scripts/polyglotta/english.vla' $house
        Write-Scratch 'scripts/instructions.txt' $sentences

        Test-Run 'a release that is no tag is not checked' ($asking + @('-Since', 'v9.9.9')) 2 @('v9.9.9 names no commit', '=== SPELLINGS NOT CHECKED') ''
        Test-Run 'no door is not checked' @('-Door', (Join-Path $scratch 'nowhere.exe'), '-Since', 'v0.1.0') 2 @('no door at', '=== SPELLINGS NOT CHECKED') ''
        Test-Run 'no door built is not checked, and the command is named' @('-Since', 'v0.1.0') 2 @('cargo build -p frazaro', '=== SPELLINGS NOT CHECKED') ''

        # A door the script finds is held to its sources; one it is handed is
        # the caller's word.
        $built = Join-Path $scratch "target/debug/frazaro$exeSuffix"
        $null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $built)
        Copy-Item -LiteralPath $asked.Door -Destination $built
        Write-Scratch 'cli/src/main.rs' '// a source'
        (Get-Item -LiteralPath $built).LastWriteTimeUtc = [DateTime]::UtcNow.AddHours(-2)
        (Get-Item -LiteralPath (Join-Path $scratch 'cli/src/main.rs')).LastWriteTimeUtc = [DateTime]::UtcNow.AddHours(-1)
        Test-Run 'a door older than a source is not asked' @('-Since', 'v0.1.0') 2 @('is older than cli/src/main.rs', 'cargo build -p frazaro', '=== SPELLINGS NOT CHECKED') ''
        (Get-Item -LiteralPath $built).LastWriteTimeUtc = [DateTime]::UtcNow
        Test-Run 'a door newer than its sources is asked' @('-Since', 'v0.1.0') 0 @('=== SPELLINGS KEPT since v0.1.0: 2 comparisons') 'NOT KEPT'

        Remove-Item -LiteralPath (Join-Path $scratch 'books/dialect.vla')
        Test-Run 'a book the manifest names and the tree lacks is not checked' ($asking + @('-Since', 'v0.1.0')) 2 @('books/dialect.vla', '=== SPELLINGS NOT CHECKED since v0.1.0') ''
    } catch {
        Write-Output "  the control stopped: $($_.Exception.Message)"
        $wrong.Add('the control itself')
    } finally {
        Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
    }
    if ($wrong.Count -eq 0) {
        Write-Output '=== CONTROL OK: the script passes what is kept and fails each way a spelling is not ==='
        exit 0
    }
    Write-Output "=== CONTROL FAILED: $($wrong.Count) of its runs did not behave as its header says ==="
    exit 1
}

# --- the check -----------------------------------------------------------------

$notKept = New-Object System.Collections.Generic.List[string]
$notChecked = New-Object System.Collections.Generic.List[string]
$notes = New-Object System.Collections.Generic.List[string]
$thenRoot = ''
# The rows of the file of changes under the release compared, or nothing.
$entries = $null
# The kinds of its rows that no comparison could find, since the comparison
# that finds them stopped before its rows: they are not called unfound.
$uncompared = New-Object System.Collections.Generic.List[string]
# Its rows under other releases, said where something is not kept.
$elsewhereSaid = ''

# The last line, and the exit.
function Complete-Check([int]$comparisons) {
    # The file of changes is held to what was found, where everything was
    # asked: a row it accepts that no comparison found is a problem of its
    # own, so the file says what changed and nothing more.
    $meant = New-Object System.Collections.ArrayList
    # A row at any place stands for as many rows as it was found.
    $rowsMeant = 0
    if ($null -ne $entries) {
        foreach ($entry in $entries) {
            if ($entry.Hits -eq 0) { continue }
            $null = $meant.Add($entry)
            if ($entry.Any) { $rowsMeant += $entry.Hits } else { $rowsMeant++ }
        }
        if ($notChecked.Count -eq 0) {
            $kinds = @(@('sentence', 'then', 'now', 'line') | Where-Object { -not $uncompared.Contains($_) })
            foreach ($unfound in (Get-Unfound $entries $kinds)) { $notKept.Add("$changed, $unfound") }
        } elseif ($entries.Count -gt 0) {
            $notes.Add("$changed is not held to what was found while a comparison is not checked")
        }
    }
    if ($meant.Count -gt 0) {
        Write-Output "  accepted since ${Since}, by ${changed}:"
        $reason = $null
        foreach ($entry in $meant) {
            if (-not [string]::Equals($entry.Reason, $reason, [System.StringComparison]::Ordinal)) {
                $reason = $entry.Reason
                Write-Output "      because $reason"
            }
            Write-Output "          $(Format-Entry $entry)"
        }
    }
    # A note is a line, and what it lists stands under it.
    foreach ($note in $notes) {
        $parts = @($note -split "`n")
        Write-Output "  note: $($parts[0])"
        for ($i = 1; $i -lt $parts.Count; $i++) { Write-Output "          $($parts[$i])" }
    }
    if ($thenRoot -ne '') {
        if ($Keep) { Write-Output "  the files of $Since are kept at $thenRoot" }
        else { Remove-Item -LiteralPath $thenRoot -Recurse -Force -ErrorAction SilentlyContinue }
    }
    $from = if ($Since -ne '') { " since $Since" } else { '' }
    if ($notKept.Count -eq 0 -and $notChecked.Count -eq 0) {
        if ($meant.Count -eq 0) {
            Write-Output "=== SPELLINGS KEPT${from}: $comparisons comparisons, and no sentence the release read is read differently or refused ==="
        } else {
            $rows = if ($rowsMeant -eq 1) { '1 row accepted as changed on purpose' } else { "$rowsMeant rows accepted as changed on purpose" }
            Write-Output "=== SPELLINGS KEPT${from}: $comparisons comparisons, $rows, and no other sentence the release read is read differently or refused ==="
        }
        exit 0
    }
    Write-Output ''
    foreach ($problem in $notKept) { Write-Output "  NOT KEPT: $problem" }
    foreach ($problem in $notChecked) { Write-Output "  NOT CHECKED: $problem" }
    if ($notKept.Count -gt 0) {
        if ($elsewhereSaid -ne '') { Write-Output "  $elsewhereSaid" }
        if (-not $Keep) { Write-Output '  -Keep keeps the release''s files and prints the command that shows every row' }
        Write-Output "=== SPELLINGS NOT KEPT${from}: $($notKept.Count + $notChecked.Count) problem(s), named above (SD-4: a shipped spelling keeps its meaning) ==="
        exit 1
    }
    Write-Output "=== SPELLINGS NOT CHECKED${from}: $($notChecked.Count) problem(s), named above ==="
    exit 2
}

# 1. The release.
if ($Since -eq '') {
    $described = Invoke-Git @('describe', '--tags', '--abbrev=0', '--match', 'v[0-9]*', 'HEAD') ''
    if ($described.ExitCode -ne 0 -or $described.Out.Trim() -eq '') {
        Write-Output '=== SPELLINGS KEPT? (SD-4: a shipped spelling keeps its meaning) ==='
        $notChecked.Add('no release''s tag (v<number>...) is an ancestor of HEAD - name one with -Since')
        Complete-Check 0
    }
    $Since = $described.Out.Trim()
}
Write-Output "=== SPELLINGS KEPT? Every sentence $Since read, asked of the phrasebooks as they stand (SD-4) ==="
$commit = Invoke-Git @('rev-parse', '--verify', '--quiet', "${Since}^{commit}") ''
if ($commit.ExitCode -ne 0) {
    $notChecked.Add("$Since names no commit of this repository")
    Complete-Check 0
}

# The changes that are meant: the rows of scripts\spellings_changed.txt under
# this release. A file that cannot be read accepts nothing, and nothing is
# checked by it.
$accepts = Join-Path $Root ($changed.Replace('/', [System.IO.Path]::DirectorySeparatorChar))
if (Test-Path -LiteralPath $accepts -PathType Leaf) {
    $read = Read-Changed ([System.IO.File]::ReadAllText($accepts))
    if ($read.Problems.Count -gt 0) {
        foreach ($problem in $read.Problems) { $notChecked.Add("$changed, $problem") }
        Complete-Check 0
    }
    $elsewhere = New-Object System.Collections.Generic.List[string]
    foreach ($tag in $read.Sections.Keys) {
        if ([string]::Equals($tag, $Since, [System.StringComparison]::Ordinal)) { $entries = $read.Sections[$tag] }
        elseif ($read.Sections[$tag].Count -gt 0) { $elsewhere.Add("$tag ($($read.Sections[$tag].Count))") }
    }
    if ($elsewhere.Count -gt 0) { $elsewhereSaid = "$changed holds rows under other releases, which are no part of this comparison: $(($elsewhere.ToArray()) -join ', ')" }
}

# 2. The door.
$asked = Resolve-Door
if ($asked.Door -eq '') {
    $notChecked.Add($asked.Why)
    Complete-Check 0
}
$Door = $asked.Door
Write-Output ("  the door: {0}, built {1}" -f $Door, (Get-Item -LiteralPath $Door).LastWriteTime.ToString('yyyy-MM-dd HH:mm'))

# 3. The books, the release's and this tree's.
$listed = Invoke-Git @('ls-tree', '-r', '--name-only', $Since, '--', 'distros') ''
$thenManifests = @((Get-Lines $listed.Out) | Where-Object { $_ -match '^distros/[^/]+/distro\.vla$' } | Sort-Object)
if ($thenManifests.Count -eq 0) {
    $notChecked.Add("$Since holds no distros/<name>/distro.vla, so it names no book - name a later release with -Since")
    Complete-Check 0
}
$thenRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("frazaro_spellings_{0}_{1}" -f $PID, [DateTime]::UtcNow.Ticks)
$null = New-Item -ItemType Directory -Force -Path $thenRoot
$thenRoot = $thenRoot.Replace('\', '/').TrimEnd('/')

# A file of the release taken out as a checkout would write it, and held to
# its blob: the path of the copy. A failure is thrown, and is the
# comparison's.
$taken = @{}
function Save-Then([string]$path) {
    if ($taken.ContainsKey($path)) { return $taken[$path] }
    $to = "$thenRoot/$path"
    $null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $to)
    $blob = Invoke-Git @('rev-parse', '--verify', '--quiet', "${Since}:$path") ''
    if ($blob.ExitCode -ne 0) { throw "$Since holds no $path" }
    $out = Invoke-Git @('cat-file', '--filters', "${Since}:$path") $to
    if ($out.ExitCode -ne 0) { throw "git could not take $path out of ${Since}: $($out.Err.Trim())" }
    $again = Invoke-Git @('hash-object', "--path=$path", '--', $to) ''
    if ($again.ExitCode -ne 0 -or $again.Out.Trim() -ne $blob.Out.Trim()) {
        # Not the blob as a checkout writes it: the blob itself, then.
        $out = Invoke-Git @('cat-file', 'blob', "${Since}:$path") $to
        $again = Invoke-Git @('hash-object', '--no-filters', '--', $to) ''
        if ($out.ExitCode -ne 0 -or $again.Out.Trim() -ne $blob.Out.Trim()) { throw "$path could not be taken out of $Since whole" }
    }
    $taken[$path] = $to
    return $to
}

# A file of this tree a manifest names: its path, or a failure thrown.
function Get-Now([string]$path) {
    $here = Join-Path $Root ($path.Replace('/', [System.IO.Path]::DirectorySeparatorChar))
    if (-not (Test-Path -LiteralPath $here -PathType Leaf)) { throw "a manifest names $path, which is not in this tree" }
    return $here
}

# A path the door printed, as this script says it.
function Format-Said([string]$text) {
    $said = $text.Replace("$thenRoot/", "${Since}:")
    foreach ($separator in @('\', '/')) {
        $said = $said.Replace($Root + $separator, '').Replace($Root.Replace('\', '/') + $separator, '')
    }
    return $said
}

# The comparisons: a chain the release proved and the chain of the same name
# today, each once though two distros name it.
$comparisons = New-Object System.Collections.ArrayList
$seen = @{}
$newBooks = New-Object System.Collections.Generic.List[string]
foreach ($manifestPath in $thenManifests) {
    $folder = Split-Path -Parent $manifestPath
    $folder = $folder.Replace('\', '/')
    $distro = Split-Path -Leaf $folder
    $thenText = Invoke-Git @('cat-file', 'blob', "${Since}:$manifestPath") ''
    $then = Read-Manifest $folder $thenText.Out
    if ($null -eq $then.Base) { $notChecked.Add("${Since}:$manifestPath names no phrasebook"); continue }
    $herePath = Join-Path $Root ($manifestPath.Replace('/', [System.IO.Path]::DirectorySeparatorChar))
    if (-not (Test-Path -LiteralPath $herePath -PathType Leaf)) {
        $notKept.Add("the distro $distro shipped with $Since and this tree has no $manifestPath - every sentence its books read is lost")
        continue
    }
    $now = Read-Manifest $folder ([System.IO.File]::ReadAllText($herePath))
    if ($null -eq $now.Base) { $notChecked.Add("$manifestPath names no phrasebook"); continue }
    $nowByName = @{}
    foreach ($book in $now.Others) { if (-not $nowByName.ContainsKey($book.Name)) { $nowByName[$book.Name] = $book } }
    $pairs = New-Object System.Collections.ArrayList
    $null = $pairs.Add(@{ Label = $then.Base.Name; ThenBook = ''; NowBook = '' })
    foreach ($book in $then.Others) {
        if (-not $nowByName.ContainsKey($book.Name)) {
            $notKept.Add("the book $($book.Name) shipped with $Since in the distro $distro, and its manifest names no book of that name now - every sentence it read is lost")
            continue
        }
        $null = $pairs.Add(@{ Label = "$($book.Name) over $($then.Base.Name)"; ThenBook = $book.Path; NowBook = $nowByName[$book.Name].Path })
    }
    $thenNames = @{}
    foreach ($book in $then.Others) { $thenNames[$book.Name] = $true }
    foreach ($book in $now.Others) {
        if (-not $thenNames.ContainsKey($book.Name) -and -not $newBooks.Contains($book.Name)) { $newBooks.Add($book.Name) }
    }
    foreach ($pair in $pairs) {
        $key = @($then.Prelude, $then.Base.Path, $pair.ThenBook, $now.Prelude, $now.Base.Path, $pair.NowBook) -join '|'
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        $null = $comparisons.Add(@{
            Label = $pair.Label
            ThenPrelude = $then.Prelude; ThenBase = $then.Base.Path; ThenBook = $pair.ThenBook
            NowPrelude = $now.Prelude; NowBase = $now.Base.Path; NowBook = $pair.NowBook
        })
    }
}
$hereManifests = @(Get-ChildItem -LiteralPath (Join-Path $Root 'distros') -Directory -ErrorAction SilentlyContinue | Where-Object { Test-Path -LiteralPath (Join-Path $_.FullName 'distro.vla') } | ForEach-Object { "distros/$($_.Name)/distro.vla" })
foreach ($manifestPath in $hereManifests) {
    if ($thenManifests -notcontains $manifestPath) { $newBooks.Add("the distro $(Split-Path -Leaf (Split-Path -Parent $manifestPath))") }
}

# 4. Each comparison, by the door.

# The door asked for the counts, and held to its own exit code: @{ Ran; Kept;
# Changed; Lost; Moved; Gained; Asked; Why; Notes }.
function Measure-Kept([string[]]$words) {
    $ran = Invoke-Tool $Door (@('diff-phrasebook') + $words + @('--counts', '--kept')) ''
    $heard = New-Object System.Collections.Generic.List[string]
    foreach ($line in (Get-Lines $ran.Err)) {
        if ($line.Trim() -ne '' -and $line -notmatch 'sentences asked (is|are) read differently or refused now') { $heard.Add((Format-Said ($line -replace '^frazaro: ', ''))) }
    }
    $counts = [regex]::Match($ran.Out, '(?m)^diff-phrasebook: changed (\d+) lost (\d+) moved (\d+) gained (\d+) asked (\d+) ')
    if (-not $counts.Success) {
        $why = if ($heard.Count -gt 0) { $heard -join ' / ' } else { "the door exited $($ran.ExitCode) and said nothing" }
        return @{ Ran = $false; Why = $why; Notes = @() }
    }
    $found = @{
        Ran = $true; Why = ''; Notes = $heard.ToArray()
        Changed = [int]$counts.Groups[1].Value; Lost = [int]$counts.Groups[2].Value; Moved = [int]$counts.Groups[3].Value
        Gained = [int]$counts.Groups[4].Value; Asked = [int]$counts.Groups[5].Value
    }
    $found.Kept = ($found.Changed + $found.Lost -eq 0)
    # The door's own verdict and its counts are two sayings of one thing.
    if (($ran.ExitCode -eq 0) -ne $found.Kept -or ($ran.ExitCode -ne 0 -and $ran.ExitCode -ne 1)) {
        return @{ Ran = $false; Why = "the door exited $($ran.ExitCode) beside changed $($found.Changed) and lost $($found.Lost)"; Notes = @() }
    }
    return $found
}

# The rows that are the reason, as the door prints them.
function Get-Reasons([string[]]$words) {
    $ran = Invoke-Tool $Door (@('diff-phrasebook') + $words) ''
    return @((Get-Lines $ran.Out) | Where-Object { $_.StartsWith('(changed ') -or $_.StartsWith('(lost ') })
}

$given = New-Object 'System.Collections.Generic.Dictionary[string,bool]'
$unrecorded = New-Object System.Collections.Generic.List[string]
$made = 0
# One comparison said: its line, its rows where it is not kept, its notes.
function Write-Compared([string]$label, [string]$way, [string[]]$words, [int]$rows) {
    $found = Measure-Kept $words
    if (-not $found.Ran) {
        Write-Output "  ${label}, ${way}: NOT CHECKED - $($found.Why)"
        $notChecked.Add("${label}, ${way}: $($found.Why)")
        return
    }
    $script:made++
    foreach ($note in $found.Notes) { if (-not $notes.Contains($note)) { $notes.Add($note) } }
    $counts = "asked $($found.Asked); changed $($found.Changed), lost $($found.Lost), moved $($found.Moved), gained $($found.Gained)"
    if ($rows -ge 0 -and $found.Asked -ne $rows) {
        Write-Output "  ${label}, ${way}: NOT CHECKED - the file holds $rows rows and the door asked $($found.Asked)"
        $notChecked.Add("${label}, ${way}: the file holds $rows rows and the door asked $($found.Asked)")
        return
    }
    if ($found.Asked -eq 0) {
        Write-Output "  ${label}, ${way}: NOT CHECKED - no sentence was asked"
        $notChecked.Add("${label}, ${way}: no sentence was asked")
        return
    }
    if ($found.Kept) {
        Write-Output "  ${label}, ${way}: KEPT ($counts)"
        return
    }
    # The rows that are the reason. A row an earlier comparison gave is not
    # this one's own: a sentence of a base is not kept under each dialect
    # over it, and is one problem.
    $reasons = Get-Reasons $words
    if ($reasons.Count -ne $found.Changed + $found.Lost) {
        Write-Output "  ${label}, ${way}: NOT CHECKED - the door counted $($found.Changed + $found.Lost) sentences changed or lost and printed $($reasons.Count) rows of them"
        $notChecked.Add("${label}, ${way}: the door counted $($found.Changed + $found.Lost) sentences changed or lost and printed $($reasons.Count) rows of them")
        return
    }
    # A row the file of changes accepts is no reason: it is said once, with
    # its reason, after the comparisons.
    $open = New-Object System.Collections.Generic.List[string]
    foreach ($row in $reasons) {
        if ($null -eq (Find-Accepted $entries 'sentence' '' $row)) { $open.Add($row) }
    }
    $meant = $reasons.Count - $open.Count
    if ($open.Count -eq 0) {
        Write-Output "  ${label}, ${way}: KEPT ($counts; each changed or lost is accepted)"
        return
    }
    if ($meant -gt 0) { $counts = "$counts; $meant of them accepted" }
    $own = @($open | Where-Object { -not $given.ContainsKey($_) })
    foreach ($row in $own) { $given[$row] = $true }
    $above = $open.Count - $own.Count
    if ($own.Count -eq 0) {
        Write-Output "  ${label}, ${way}: NOT KEPT, by the $above given above and none of its own ($counts)"
        return
    }
    Write-Output "  ${label}, ${way}: NOT KEPT ($counts)"
    $notKept.Add("${label}, ${way}: $($found.Changed) changed and $($found.Lost) lost")
    for ($i = 0; $i -lt $own.Count -and $i -lt $rowsShown; $i++) { Write-Output "      $($own[$i])" }
    if ($own.Count -gt $rowsShown) { Write-Output "      ... and $($own.Count - $rowsShown) more" }
    if ($above -gt 0) { Write-Output "      ... and the $above given above" }
    if ($Keep) { Write-Output "      every row: $(Format-Arg $Door) diff-phrasebook $(@($words | ForEach-Object { Format-Arg $_ }) -join ' ')" }
}

foreach ($compared in $comparisons) {
    try {
        $nowBase = Get-Now $compared.NowBase
        $thenBase = Save-Then $compared.ThenBase
        $newer = @()
        $older = @()
        if ($compared.NowPrelude -ne '') { $newer = @('--prelude', (Get-Now $compared.NowPrelude)) }
        if ($compared.ThenPrelude -ne '') { $older = @('--old-prelude', (Save-Then $compared.ThenPrelude)) }
        if ($compared.ThenBook -eq '') {
            $words = @($thenBase, $nowBase) + $older + $newer
            $nowChain = @($nowBase)
            $recordPath = $compared.ThenBase
        } else {
            $nowBook = Get-Now $compared.NowBook
            $words = @((Save-Then $compared.ThenBook), $nowBook, '--old-over', $thenBase, '--over', $nowBase) + $older + $newer
            $nowChain = @($nowBook, '--over', $nowBase)
            $recordPath = $compared.ThenBook
        }
        Write-Compared $compared.Label "by its phrasebook at $Since" $words -1
        # The readings the release recorded beside the book, where it did.
        $recordPath = $recordPath -replace '\.vla$', '_readings.txt'
        $held = Invoke-Git @('cat-file', '-e', "${Since}:$recordPath") ''
        if ($held.ExitCode -eq 0) {
            $record = Save-Then $recordPath
            $rows = (Get-Lines ([System.IO.File]::ReadAllText($record))).Count
            Write-Compared $compared.Label "by its readings at $Since" (@($nowChain[0], '--readings', $record) + @($nowChain | Select-Object -Skip 1) + $newer) $rows
        } else {
            $unrecorded.Add($compared.Label)
        }
    } catch {
        Write-Output "  $($compared.Label): NOT CHECKED - $($_.Exception.Message)"
        $notChecked.Add("$($compared.Label): $($_.Exception.Message)")
    }
}

function Join-Names([string[]]$all, [string]$word = 'or') {
    if ($all.Count -le 2) { return ($all -join " $word ") }
    return (($all[0..($all.Count - 2)] -join ', ') + ", $word " + $all[$all.Count - 1])
}

# 5. The corpus: the program the release shipped, with the translation it
# recorded beside it.

# What the door complained of, on one line.
function Get-Complaint([string]$err) {
    $heard = New-Object System.Collections.Generic.List[string]
    foreach ($line in (Get-Lines $err)) {
        if ($line.Trim() -ne '') { $heard.Add((Format-Said ($line.Trim() -replace '^frazaro: ', ''))) }
    }
    if ($heard.Count -eq 0) { return 'the door said nothing' }
    return ($heard.ToArray() -join ' / ')
}

# A translation read: its rows, an empty line and the writer's stamp aside;
# the place each row stands under, a step's number or the first line of a
# form that stands at the margin; the sentence of each step, from the table
# the translation ends on; and its macro definitions apart, each a line as
# both doors print them, by name, with the docstring taken out. A string is
# a docstring only where something follows it, or it is the macro's body.
function Read-Translation([string]$text) {
    $read = @{
        Rows = (New-Object System.Collections.Generic.List[string])
        Places = (New-Object System.Collections.Generic.List[string])
        Steps = (New-Object 'System.Collections.Generic.Dictionary[string,string]')
        Macros = (New-Object 'System.Collections.Generic.Dictionary[string,string]')
        StepCount = 0
    }
    $place = ''
    $first = $true
    foreach ($line in (Get-Lines $text)) {
        if ($line.Trim() -eq '') { continue }
        if ($first) {
            $first = $false
            if ($line.StartsWith('; GENERATED')) { continue }
        }
        if ($line.StartsWith('(defmacro ')) {
            $name = [regex]::Match($line, '^\(defmacro \(?([^\s()]+)').Groups[1].Value
            $read.Macros[$name] = [regex]::Replace($line, '^(\(defmacro \([^()]*\))\s*"(?:[^"\\]|\\.)*"(?=\s*[^\s)])', '$1')
            continue
        }
        if (-not [char]::IsWhiteSpace($line[0])) {
            $place = 'form:' + $line
        } elseif ($line -cmatch '^\s+\(set! vla-step (\d+)\)\s*$') {
            $place = 'step:' + $Matches[1]
            $read.StepCount++
        }
        $read.Rows.Add($line)
        $read.Places.Add($place)
        if ($place.StartsWith('form:(function vla-step-text ') -and $line -cmatch '^\s+\(case \((\d+)\) \(return "(.*)"\)\)\s*$') {
            $read.Steps[$Matches[1]] = ($Matches[2] -replace '\\(.)', '$1')
        }
    }
    return $read
}

# A place as it is said: the step's sentence with its line, as the
# translation's own table has it, or the form's first line.
function Format-Place([string]$place, $steps) {
    if ($place.StartsWith('step:')) {
        $number = $place.Substring(5)
        if ($steps.ContainsKey($number)) { return '"' + $steps[$number] + '"' }
        return "step $number"
    }
    $said = if ($place.StartsWith('form:')) { $place.Substring(5) } else { 'the first rows' }
    if ($said.Length -gt 72) { $said = $said.Substring(0, 72) + ' ...' }
    return $said
}

# The line of the program each step of a translation stands for, by the
# step's number, from the table the translation ends on.
function Get-StepLines($read) {
    $lineOf = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    foreach ($number in $read.Steps.Keys) {
        $at = [regex]::Match($read.Steps[$number], '\[line (\d+)\]$')
        if ($at.Success) { $lineOf[$number] = $at.Groups[1].Value }
    }
    return ,$lineOf
}

# A translation with the steps of some lines of its program taken out: the
# rows that stand under each, and its row of the table of sentences. This is
# what a line gone on purpose takes with it.
function Remove-Steps($read, $lines) {
    $lineOf = Get-StepLines $read
    $less = @{
        Rows = (New-Object System.Collections.Generic.List[string])
        Places = (New-Object System.Collections.Generic.List[string])
        Steps = $read.Steps
        Macros = $read.Macros
        StepCount = $read.StepCount
    }
    for ($i = 0; $i -lt $read.Rows.Count; $i++) {
        $place = $read.Places[$i]
        $number = ''
        if ($place.StartsWith('step:')) { $number = $place.Substring(5) }
        elseif ($place.StartsWith('form:(function vla-step-text ') -and $read.Rows[$i] -cmatch '^\s+\(case \((\d+)\) \(return ') { $number = $Matches[1] }
        if ($number -ne '' -and $lineOf.ContainsKey($number) -and $lines.ContainsKey([int]$lineOf[$number])) {
            if ($read.Rows[$i] -cmatch '^\s+\(set! vla-step \d+\)\s*$') { $less.StepCount = $less.StepCount - 1 }
            continue
        }
        $less.Rows.Add($read.Rows[$i])
        $less.Places.Add($place)
    }
    return $less
}

# A translation's steps said by the lines they stand for, where they are said
# by their numbers: the three rows that carry a step's number, each given its
# line's with an @ before it. A step counts the sentences before it, so with a
# line taken out of the program every later step has another number and the
# same line.
function Set-StepLines($read) {
    $lineOf = Get-StepLines $read
    $shapes = @(
        '^(\s+\(set! vla-step )(\d+)(\)\s*)$',
        '^(\s+\(if \(vlatraceon\) \(then \(vlatracestep )(\d+)( \(vla-step-text )\d+(\)\)\)\)\s*)$',
        '^(\s+\(case \()(\d+)(\) \(return ".*"\)\)\s*)$'
    )
    for ($i = 0; $i -lt $read.Rows.Count; $i++) {
        foreach ($shape in $shapes) {
            $at = [regex]::Match($read.Rows[$i], $shape)
            if (-not $at.Success) { continue }
            $number = $at.Groups[2].Value
            if ($lineOf.ContainsKey($number)) {
                $line = '@' + $lineOf[$number]
                if ($at.Groups.Count -eq 5) { $read.Rows[$i] = $at.Groups[1].Value + $line + $at.Groups[3].Value + $line + $at.Groups[4].Value }
                else { $read.Rows[$i] = $at.Groups[1].Value + $line + $at.Groups[3].Value }
            }
            break
        }
    }
}

# The lines of a compiled program that hold anything, each trimmed and
# without the tags the emitter ends a line on (' vla:N src:M): they say where
# a line came from, so a row more or less above would move every one below.
function Get-CodeLines([string]$text) {
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($line in (Get-Lines $text)) {
        $said = ($line -replace "\s*' vla:\d+(?: src:\d+)?\s*$", '').Trim()
        if ($said -ne '') { $found.Add($said) }
    }
    return ,$found
}

# Some lines of a list said for a note: each text once, with how often,
# the most frequent first and then as they stand.
function Format-Counted($lines, $indexes, [string]$word) {
    $times = New-Object 'System.Collections.Generic.Dictionary[string,int]'
    $order = New-Object System.Collections.Generic.List[string]
    foreach ($i in $indexes) {
        $text = $lines[$i]
        if ($times.ContainsKey($text)) { $times[$text] = $times[$text] + 1 }
        else {
            $times[$text] = 1
            $order.Add($text)
        }
    }
    # Windows PowerShell's sort keeps no order of its own between equals, so
    # the place each text first stands at is its second key.
    $ranked = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $order.Count; $i++) {
        $null = $ranked.Add((New-Object psobject -Property @{ Said = $order[$i]; Often = $times[$order[$i]]; Rank = $i }))
    }
    $said = New-Object System.Collections.Generic.List[string]
    foreach ($one in @($ranked | Sort-Object -Property @{ Expression = { $_.Often }; Descending = $true }, @{ Expression = { $_.Rank }; Descending = $false })) {
        $often = if ($one.Often -eq 1) { 'once' } else { "$($one.Often) times" }
        $said.Add("${word}, ${often}: $($one.Said)")
    }
    return ,$said
}

function Format-Macros([int]$count, [string]$one, [string]$many) {
    if ($count -eq 1) { return "1 $one" }
    return "$count $many"
}

$program = 'scripts/instructions.txt'
$recorded = 'scripts/instructions_golden.vla'
# What the treaty translates the program under: the prelude, and the English
# phrasebook.
$under = @('scripts/prelude.vla', 'scripts/polyglotta/english.vla')
$shipped = $true
foreach ($path in @($program, $recorded)) {
    $there = Invoke-Git @('cat-file', '-e', "${Since}:$path") ''
    if ($there.ExitCode -ne 0) { $shipped = $false }
}
if (-not $shipped) {
    $notes.Add("$Since holds no $program with its translation, ${recorded}: no program the release shipped is asked")
} else {
    $way = "by its translation at $Since"
    try {
        $wasProgram = Save-Then $program
        $wasWritten = [System.IO.File]::ReadAllText((Save-Then $recorded))
        $files = New-Object System.Collections.Generic.List[string]
        foreach ($path in $under) {
            $here = Join-Path $Root ($path.Replace('/', [System.IO.Path]::DirectorySeparatorChar))
            if (-not (Test-Path -LiteralPath $here -PathType Leaf)) { throw "this tree has no $path, which the release's program is translated under" }
            $files.Add($here)
        }
        # A program that says nothing, translated first: where the door
        # refuses that, the phrasebook does not load, and nothing was asked.
        $nothing = "$thenRoot/nothing.txt"
        [System.IO.File]::WriteAllText($nothing, '', $utf8)
        $loads = Invoke-Tool $Door @('translate-vla', $nothing, '--prelude', $files[0], '--phrasebook', $files[1]) ''
        if ($loads.ExitCode -ne 0) { throw "$($under[1]) does not load - $(Get-Complaint $loads.Err)" }
        # A line the file of changes says is gone on purpose is taken out of
        # the release's program before it is translated, its line left empty
        # so that every other line keeps its number: a spelling retired is
        # read no longer, and the door stops at the first sentence it
        # refuses.
        $programAsked = $wasProgram
        $retired = New-Object 'System.Collections.Generic.Dictionary[int,bool]'
        if ($null -ne $entries) {
            $programLines = Get-Lines ([System.IO.File]::ReadAllText($wasProgram))
            foreach ($entry in $entries) {
                if ($entry.Kind -cne 'line' -or $entry.Number -lt 1 -or $entry.Number -gt $programLines.Count) { continue }
                if ([string]::Equals($programLines[$entry.Number - 1].Trim(), $entry.Said, [System.StringComparison]::Ordinal)) { $retired[$entry.Number] = $true }
            }
            if ($retired.Count -gt 0) {
                for ($n = 1; $n -le $programLines.Count; $n++) { if ($retired.ContainsKey($n)) { $programLines[$n - 1] = '' } }
                $programAsked = "$thenRoot/program_less.txt"
                [System.IO.File]::WriteAllText($programAsked, (($programLines.ToArray() -join "`r`n") + "`r`n"), $utf8)
            }
        }
        $translating = @('translate-vla', $programAsked, '--prelude', $files[0], '--phrasebook', $files[1])
        $ran = Invoke-Tool $Door $translating ''
        if ($ran.ExitCode -ne 0) {
            # The phrasebook loads, so this is the program's own: a sentence
            # the release translated is refused now. The door stops at the
            # first.
            $made++
            Write-Output "  instructions.txt, ${way}: NOT KEPT - the release's program is translated no longer: $(Get-Complaint $ran.Err)"
            $notKept.Add("instructions.txt, ${way}: the release's program is translated no longer")
            $uncompared.Add('then')
            $uncompared.Add('now')
        } else {
            $was = Read-Translation $wasWritten
            $is = Read-Translation $ran.Out
            if ($was.Rows.Count -eq 0) { throw "the translation $Since recorded holds no row" }
            if ($retired.Count -gt 0) {
                # What the lines gone on purpose took with them: their steps,
                # out of the release's translation, and every later step's
                # number, which both translations then say by its line.
                $was = Remove-Steps $was $retired
                Set-StepLines $was
                Set-StepLines $is
            }
            $made++
            $gone = Get-Unpaired $was.Rows $is.Rows
            $come = Get-Unpaired $is.Rows $was.Rows
            # The same rows, then: the first that stands elsewhere, if one does.
            $apart = -1
            if ($gone.Count -eq 0 -and $come.Count -eq 0) {
                for ($i = 0; $i -lt $was.Rows.Count; $i++) {
                    if (-not [string]::Equals($was.Rows[$i], $is.Rows[$i], [System.StringComparison]::Ordinal)) { $apart = $i; break }
                }
            }
            # A row the file of changes accepts, at its place, is no reason.
            $openGone = New-Object System.Collections.Generic.List[int]
            $openCome = New-Object System.Collections.Generic.List[int]
            foreach ($i in $gone) {
                if ($null -eq (Find-Accepted $entries 'then' (Format-Place $was.Places[$i] $was.Steps) ($was.Rows[$i].Trim()))) { $openGone.Add($i) }
            }
            foreach ($i in $come) {
                if ($null -eq (Find-Accepted $entries 'now' (Format-Place $is.Places[$i] $is.Steps) ($is.Rows[$i].Trim()))) { $openCome.Add($i) }
            }
            $meant = $gone.Count + $come.Count - $openGone.Count - $openCome.Count
            $size = "$($was.Rows.Count) rows of $($was.StepCount) steps"
            $leftOut = if ($retired.Count -gt 0) { "the $(Format-Macros $retired.Count 'line' 'lines') gone on purpose left out" } else { '' }
            if ($leftOut -ne '') { $size += ", $leftOut" }
            if ($openGone.Count -eq 0 -and $openCome.Count -eq 0 -and $apart -lt 0) {
                if ($meant -eq 0) { Write-Output "  instructions.txt, ${way}: KEPT ($size, each written as the release wrote it)" }
                else { Write-Output "  instructions.txt, ${way}: KEPT ($size; $($gone.Count) gone and $($come.Count) new, each accepted)" }
            } else {
                if ($apart -ge 0) {
                    Write-Output "  instructions.txt, ${way}: NOT KEPT ($size, the release's own and in another order from row $($apart + 1))"
                    $notKept.Add("instructions.txt, ${way}: the release's rows are written in another order")
                    Write-Output "      at $(Format-Place $was.Places[$apart] $was.Steps)"
                    Write-Output "        then: $($was.Rows[$apart].Trim())"
                    Write-Output "        now:  $($is.Rows[$apart].Trim())"
                } else {
                    $also = if ($meant -gt 0) { "; $meant more accepted" } else { '' }
                    if ($leftOut -ne '') { $also += "; $leftOut" }
                    Write-Output "  instructions.txt, ${way}: NOT KEPT ($($openGone.Count) of the release's $($was.Rows.Count) rows gone, $($openCome.Count) new$also)"
                    $goneSaid = if ($openGone.Count -eq 1) { '1 row the release wrote is written no longer' } else { "$($openGone.Count) rows the release wrote are written no longer" }
                    $comeSaid = if ($openCome.Count -eq 1) { '1 is new' } else { "$($openCome.Count) are new" }
                    $notKept.Add("instructions.txt, ${way}: $goneSaid, and $comeSaid")
                    # The rows under the sentence each stands under, the
                    # release's first.
                    $order = New-Object System.Collections.Generic.List[string]
                    $groups = New-Object 'System.Collections.Generic.Dictionary[string,object]'
                    foreach ($side in @(@{ Read = $was; At = $openGone; Word = 'then: ' }, @{ Read = $is; At = $openCome; Word = 'now:  ' })) {
                        foreach ($i in $side.At) {
                            $place = Format-Place $side.Read.Places[$i] $side.Read.Steps
                            if (-not $groups.ContainsKey($place)) {
                                $groups[$place] = New-Object System.Collections.Generic.List[string]
                                $order.Add($place)
                            }
                            $groups[$place].Add($side.Word + $side.Read.Rows[$i].Trim())
                        }
                    }
                    $shown = 0
                    foreach ($place in $order) {
                        if ($shown -ge $rowsShown) { break }
                        Write-Output "      at $place"
                        foreach ($row in $groups[$place]) {
                            if ($shown -ge $rowsShown) { break }
                            Write-Output "        $row"
                            $shown++
                        }
                    }
                    if ($openGone.Count + $openCome.Count -gt $shown) { Write-Output "      ... and $($openGone.Count + $openCome.Count - $shown) more" }
                }
                if ($Keep) { Write-Output "      every row: $(Format-Arg $Door) $(@($translating | ForEach-Object { Format-Arg $_ }) -join ' '), beside $thenRoot/$recorded" }
            }
            # The macros, by name: named, and no part of the verdict.
            $again = New-Object System.Collections.Generic.List[string]
            $fresh = New-Object System.Collections.Generic.List[string]
            $ended = New-Object System.Collections.Generic.List[string]
            foreach ($name in $was.Macros.Keys) {
                if (-not $is.Macros.ContainsKey($name)) { $ended.Add($name) }
                elseif (-not [string]::Equals($was.Macros[$name], $is.Macros[$name], [System.StringComparison]::Ordinal)) { $again.Add($name) }
            }
            foreach ($name in $is.Macros.Keys) { if (-not $was.Macros.ContainsKey($name)) { $fresh.Add($name) } }
            foreach ($names in @($again, $fresh, $ended)) { $names.Sort([System.StringComparer]::Ordinal) }
            # The program compiled: what a macro written again, or the emitter,
            # changed of the VBA the release recorded. A row is the VLA a
            # sentence writes before its macros expand, and this is after.
            # It is shown under a note and is no part of the verdict, since
            # a release may mend what its sentences compile to.
            $compiledNote = ''
            $compiled = 'scripts/instructions_golden.vba'
            $held = Invoke-Git @('cat-file', '-e', "${Since}:$compiled") ''
            if ($held.ExitCode -eq 0) {
                try {
                    $compiling = @('translate-vba', $programAsked, '--prelude', $files[0], '--phrasebook', $files[1])
                    $ranVba = Invoke-Tool $Door $compiling ''
                    if ($ranVba.ExitCode -ne 0) { throw (Get-Complaint $ranVba.Err) }
                    $wasCode = Get-CodeLines ([System.IO.File]::ReadAllText((Save-Then $compiled)))
                    $isCode = Get-CodeLines $ranVba.Out
                    $goneCode = Get-Unpaired $wasCode $isCode
                    $comeCode = Get-Unpaired $isCode $wasCode
                    $programSaid = if ($leftOut -ne '') { "the program $Since shipped, $leftOut," } else { "the program $Since shipped" }
                    if ($goneCode.Count -eq 0 -and $comeCode.Count -eq 0) {
                        $compiledNote = "compiled to VBA, $programSaid is line for line what $Since recorded ($($wasCode.Count) lines)"
                    } else {
                        $listed = New-Object System.Collections.Generic.List[string]
                        foreach ($line in (Format-Counted $wasCode $goneCode 'gone')) { $listed.Add($line) }
                        foreach ($line in (Format-Counted $isCode $comeCode 'new')) { $listed.Add($line) }
                        $goneSaid = if ($goneCode.Count -eq 0) { 'none' } else { "$($goneCode.Count)" }
                        $comeSaid = if ($comeCode.Count -eq 0) { 'none' } else { "$($comeCode.Count)" }
                        $compiledNote = "compiled to VBA, $programSaid has $goneSaid of the $($wasCode.Count) lines $Since recorded gone and $comeSaid new, which is shown and not judged"
                        for ($i = 0; $i -lt $listed.Count -and $i -lt $rowsShown; $i++) { $compiledNote += "`n" + $listed[$i] }
                        if ($listed.Count -gt $rowsShown) { $compiledNote += "`n... and $($listed.Count - $rowsShown) more" }
                        if ($Keep) { $compiledNote += "`nevery line: $(Format-Arg $Door) $(@($compiling | ForEach-Object { Format-Arg $_ }) -join ' '), beside $thenRoot/$compiled" }
                    }
                } catch {
                    $compiledNote = "the program $Since shipped could not be compared as VBA: $($_.Exception.Message)"
                }
            }
            if ($again.Count -gt 0) {
                $weighed = if ($compiledNote -ne '') { 'what a sentence that calls one writes is not compared, and what it compiles to is the next note' } else { 'what a sentence that calls one does now is not compared here' }
                $notes.Add("$(Format-Macros $again.Count 'macro is' 'macros are') written again since $Since ($(Join-Names $again.ToArray() 'and')): $weighed")
            }
            if ($compiledNote -ne '') { $notes.Add($compiledNote) }
            if ($fresh.Count -gt 0) { $notes.Add("$(Format-Macros $fresh.Count 'macro is' 'macros are') new since $Since ($(Join-Names $fresh.ToArray() 'and'))") }
            if ($ended.Count -gt 0) { $notes.Add("$(Format-Macros $ended.Count "macro $Since defined is" "macros $Since defined are") defined no longer ($(Join-Names $ended.ToArray() 'and'))") }
        }
        # The prelude's macros are in no translation: where the prelude is
        # not the release's, that is all this can say.
        $preludeWas = Invoke-Git @('rev-parse', '--verify', '--quiet', "${Since}:$($under[0])") ''
        $preludeIs = Invoke-Git @('hash-object', "--path=$($under[0])", '--', $files[0]) ''
        if ($preludeWas.ExitCode -eq 0 -and $preludeIs.ExitCode -eq 0 -and $preludeWas.Out.Trim() -ne $preludeIs.Out.Trim()) {
            $notes.Add("$($under[0]) is not as $Since held it, and no translation carries a prelude's macros: what changed in it is not listed here")
        }
    } catch {
        Write-Output "  instructions.txt, ${way}: NOT CHECKED - $($_.Exception.Message)"
        $notChecked.Add("instructions.txt, ${way}: $($_.Exception.Message)")
    }

    $way = "by its lines at $Since"
    try {
        # The rule is the library's, which tools\check_corpus_grows.ps1 holds
        # on every push: a line the file of changes says is gone on purpose
        # is no reason.
        $here = Join-Path $Root ($program.Replace('/', [System.IO.Path]::DirectorySeparatorChar))
        $nowText = if (Test-Path -LiteralPath $here -PathType Leaf) { [System.IO.File]::ReadAllText($here) } else { '' }
        $lines = Compare-CorpusLines ([System.IO.File]::ReadAllText((Save-Then $program))) $nowText $entries
        if ($lines.Then -eq 0) { throw "the program $Since shipped says nothing" }
        $made++
        $more = $lines.Now - ($lines.Then - $lines.Gone.Count)
        $grown = if ($more -gt 0) { ", which holds $more more" } else { '' }
        if ($lines.Open.Count -eq 0) {
            if ($lines.Accepted -eq 0) { Write-Output "  instructions.txt, ${way}: KEPT ($($lines.Then) lines, each still in $program$grown)" }
            else { Write-Output "  instructions.txt, ${way}: KEPT ($($lines.Then) lines; $($lines.Accepted) gone and accepted, each other still in $program$grown)" }
        } else {
            $also = if ($lines.Accepted -gt 0) { "; $($lines.Accepted) more accepted" } else { '' }
            Write-Output "  instructions.txt, ${way}: NOT KEPT ($($lines.Open.Count) of the release's $($lines.Then) lines gone from $program$also)"
            $goneSaid = if ($lines.Open.Count -eq 1) { "1 of the lines the release shipped is in $program no longer - the corpus only grows, so it goes back as it was" } else { "$($lines.Open.Count) of the lines the release shipped are in $program no longer - the corpus only grows, so each goes back as it was" }
            $notKept.Add("instructions.txt, ${way}: $goneSaid")
            for ($i = 0; $i -lt $lines.Open.Count -and $i -lt $rowsShown; $i++) {
                Write-Output "      line $($lines.Open[$i].Line): $($lines.Open[$i].Text)"
            }
            if ($lines.Open.Count -gt $rowsShown) { Write-Output "      ... and $($lines.Open.Count - $rowsShown) more" }
        }
    } catch {
        Write-Output "  instructions.txt, ${way}: NOT CHECKED - $($_.Exception.Message)"
        $notChecked.Add("instructions.txt, ${way}: $($_.Exception.Message)")
    }
}

if ($unrecorded.Count -gt 0) { $notes.Add("$Since holds no readings of $(Join-Names $unrecorded.ToArray()): what a change to the engine did to their sentences is seen here only where the corpus says them") }
if ($newBooks.Count -gt 0) { $notes.Add("new since $Since, with nothing to keep: $(($newBooks.ToArray()) -join ', ')") }
Complete-Check $made
