<#
check_corpus_grows.ps1 - the corpus only grows: every line of the program the
last release shipped is in scripts\instructions.txt still.

WHY: SD-4 promises that a shipped spelling keeps its meaning, and CO.2 was
filed for every sentence that has ever appeared in a shipped
instructions.txt. tools\spellings_kept.ps1 holds a release to the one before
it (CO.2, 2026-12-28), and one of its four ways is this rule: no line of the
last release's program has left the tree's. While no line leaves, the last
release's program holds every sentence Frazaro has shipped, so asking the
last release is asking all of them; no release from 0.5.0 to 0.15.0 dropped
one. But that script runs at a release, and a line is reworded on an
ordinary day, in the commit that mends a rule. This is the same rule on every
push, where the line is still in somebody's hand: a line reworded goes back
as it was, and the new spelling goes in beside it.

A spelling retired on purpose is the exception, and it is written down:
scripts\spellings_changed.txt, a `line N: <the line>` row under the release
and under its reason (tools\spellings_lib.ps1 has the file's shape), and
under the row what to write instead, `write: <a sentence>` (CO.1). Such a
line passes here. A row of that file that names a line still in the program
fails here, and so do a row with nothing to write instead, one whose
sentence to write instead is no line of the program as it stands, a line of
the file that is no row and a section under a release that is no tag of the
repository: the file's shape is held on every push too. Its rows of other
kinds are the release check's to find, and are not judged here.

WHAT IT RUNS: git, to find the last release's tag that HEAD descends from
(git describe --tags --abbrev=0 --match v[0-9]*) and to read the program at
it. No door, and nothing built. Where the folder is no repository, or the
clone holds no such tag (a shallow clone: CI's `ratchets` job checks out
with its whole history for this), it says SKIPPED and exits 0, as the checks
that need the door do with none; the release check does not pass that way.

The rule itself is tools\spellings_lib.ps1's Compare-CorpusLines, which this
script and tools\spellings_kept.ps1 both call: a line that says something, a
comment (#) and an empty line aside, trimmed, paired with one of the same
text, so that a sentence said twice must be there twice.

-Control proves it can fail: a scratch repository tagged, then its program
changed in each way the rule exists to catch, and this script run over each.

House style (tools/check_*.ps1): PowerShell 5.1, host-free, no Excel, no COM,
no network; exit 0 clean, exit 1 with each line named.

Usage:  powershell -File tools\check_corpus_grows.ps1
        powershell -File tools\check_corpus_grows.ps1 -Since v0.15.0
        powershell -File tools\check_corpus_grows.ps1 -Control
#>
param(
    # The release to hold the program to: a tag. With none, the last tag of a
    # release that HEAD descends from.
    [string]$Since = '',
    # The repository. With none, the one this script is in.
    [string]$Root = '',
    [switch]$Control
)

$ErrorActionPreference = 'Stop'
if ($Root -eq '') { $Root = Split-Path -Parent $PSScriptRoot }
$Root = (Resolve-Path -LiteralPath $Root).Path
. (Join-Path $PSScriptRoot 'spellings_lib.ps1')

$program = 'scripts/instructions.txt'
$changed = 'scripts/spellings_changed.txt'
# How many lines gone are named; the rest are counted.
$linesShown = 12

# --- the control ---------------------------------------------------------------

if ($Control) {
    Write-Host '=== CONTROL: a scratch repository tagged, then its program changed in each way the rule exists to catch ==='
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $shell = (Get-Process -Id $PID).Path
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ("frazaro_corpus_control_{0}_{1}" -f $PID, [DateTime]::UtcNow.Ticks)
    $repo = Join-Path $scratch 'repo'
    $null = New-Item -ItemType Directory -Force -Path $repo
    $wrong = New-Object System.Collections.Generic.List[string]
    try {
        # A file written as a checkout writes a text there, its lines ended
        # CR LF, where the release's own is read from git with line feeds.
        function Write-Scratch([string]$folder, [string]$path, [string]$text) {
            $to = Join-Path $folder $path
            $null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $to)
            [System.IO.File]::WriteAllText($to, (($text -replace "`r`n", "`n") -replace "`n", "`r`n"), $utf8)
        }
        function Invoke-ScratchGit([string[]]$words) {
            $ran = Invoke-Tool 'git' (@('-c', 'user.name=control', '-c', 'user.email=control@example.invalid', '-c', 'commit.gpgsign=false', '-c', 'tag.gpgSign=false') + $words) ''
            if ($ran.ExitCode -ne 0) { throw "git $($words -join ' ') exited $($ran.ExitCode): $($ran.Err)" }
        }
        function Save-Scratch([string]$message, [string]$tag) {
            Invoke-ScratchGit @('-C', $repo, 'add', '-A')
            Invoke-ScratchGit @('-C', $repo, 'commit', '-q', '-m', $message)
            if ($tag -ne '') { Invoke-ScratchGit @('-C', $repo, 'tag', $tag) }
        }
        # One run of this script over a folder: what it must exit with, what
        # a line of it must say and what none may.
        function Test-Run([string]$name, [string]$folder, [string[]]$words, [int]$exit, [string[]]$must, [string]$never) {
            $ran = Invoke-Tool $shell (@('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath, '-Root', $folder) + $words) ''
            $lines = Get-Lines $ran.Out
            $said = New-Object System.Collections.Generic.List[string]
            if ($ran.ExitCode -ne $exit) { $said.Add("exit $($ran.ExitCode), not $exit") }
            foreach ($want in $must) {
                if (@($lines | Where-Object { $_.Contains($want) }).Count -eq 0) { $said.Add("no line says: $want") }
            }
            if ($never -ne '' -and @($lines | Where-Object { $_.Contains($never) }).Count -gt 0) { $said.Add("a line says: $never") }
            if ($said.Count -eq 0) { Write-Host "  ok    $name" }
            else {
                Write-Host "  WRONG $name - $($said -join '; ')"
                foreach ($line in $lines) { Write-Host "          | $line" }
                if ($ran.Err.Trim() -ne '') { Write-Host "          ! $($ran.Err.Trim())" }
                $wrong.Add($name)
            }
        }

        # A release that shipped no program, then one that shipped five
        # lines, four of them sentences and one of those said twice, then a
        # day's work past it.
        $shipped = "# what the house ships`nZap cell A1.`nStamp cell B2.`n`nZap cell A1.`nSet total to 5."
        $reason = "since v0.1.0`nbecause The house stamps no more.`n"
        Invoke-ScratchGit @('-C', $repo, 'init', '-q')
        Write-Scratch $repo '.gitattributes' '* text=auto'
        Save-Scratch 'before the program' 'v0.0.1'
        Write-Scratch $repo $program $shipped
        Save-Scratch 'the program' 'v0.1.0'
        Write-Scratch $repo 'notes.txt' 'a day past the release'
        Save-Scratch 'a day past the release' ''

        Test-Run 'the program as its release left it passes' $repo @() 0 @('OK: the corpus only grows: the 4 lines v0.1.0 shipped') 'FAIL'
        Test-Run 'a release named is the one asked' $repo @('-Since', 'v0.1.0') 0 @('the 4 lines v0.1.0 shipped') 'FAIL'
        Test-Run 'a release that shipped no program has nothing to keep' $repo @('-Since', 'v0.0.1') 0 @('OK: v0.0.1 shipped no scripts/instructions.txt') 'FAIL'
        Test-Run 'a release that is no tag fails' $repo @('-Since', 'v9.9.9') 1 @('v9.9.9 names no commit') ''

        Write-Scratch $repo $program ($shipped + "`nZap cell C3.")
        Test-Run 'a line added passes' $repo @() 0 @('are each still there, with 1 more') 'FAIL'

        Write-Scratch $repo $program ($shipped.Replace("# what the house ships`n", '').Replace("`n`n", "`n"))
        Test-Run 'a comment and an empty line dropped pass' $repo @() 0 @('OK: the corpus only grows') 'FAIL'

        Write-Scratch $repo $program ($shipped.Replace("Stamp cell B2.`n", ''))
        Test-Run 'a line dropped fails, by its number in the release''s program' $repo @() 1 @('FAIL: 1 problem(s)', 'line 3 of the program v0.1.0 shipped is gone from scripts/instructions.txt: Stamp cell B2.') ''

        Write-Scratch $repo $program ($shipped.Replace('Stamp cell B2.', 'Stamp B2.'))
        Test-Run 'a line reworded fails, in the words the release shipped' $repo @() 1 @('FAIL: 1 problem(s)', 'is gone from scripts/instructions.txt: Stamp cell B2.') ''

        Write-Scratch $repo $program ($shipped.Replace("`nZap cell A1.`nSet", "`nSet"))
        Test-Run 'a sentence said twice must be there twice' $repo @() 1 @('FAIL: 1 problem(s)', 'line 5 of the program v0.1.0 shipped is gone from scripts/instructions.txt: Zap cell A1.') ''

        Remove-Item -LiteralPath (Join-Path $repo $program)
        Test-Run 'the program gone whole fails once' $repo @() 1 @('FAIL: 1 problem(s)', 'this tree has no scripts/instructions.txt') ''

        # The changes that are meant: a line gone on purpose, written down
        # under its release and its reason, with what to write instead, which
        # the program holds in its place.
        $gone = "line 3: Stamp cell B2.`n  write: Zap cell B2."
        Write-Scratch $repo $program ($shipped.Replace('Stamp cell B2.', 'Zap cell B2.'))
        Write-Scratch $repo $changed ($reason + $gone)
        Test-Run 'a line gone on purpose, written down with its reason and what to write instead, passes' $repo @() 0 @('3 are still there and 1 gone on purpose', 'with 1 more') 'FAIL'
        Write-Scratch $repo $changed ($reason.Replace('v0.1.0', 'v0.0.1') + $gone)
        Test-Run 'a line written down under another release is not accepted' $repo @() 1 @('line 3 of the program v0.1.0 shipped is gone') ''
        Write-Scratch $repo $changed ($reason + $gone.Replace('Stamp cell B2.', 'Stamp cell B3.'))
        Test-Run 'a line written down in other words is not accepted, and the row is held too' $repo @() 1 @('FAIL: 2 problem(s)', 'line 3 of the program v0.1.0 shipped is gone', 'scripts/spellings_changed.txt, line 3 accepts a change that is not there: line 3: Stamp cell B3.') ''
        Write-Scratch $repo $changed ($reason + 'line 3: Stamp cell B2.')
        Test-Run 'a line gone with nothing to write instead fails' $repo @() 1 @('FAIL: 1 problem(s)', 'scripts/spellings_changed.txt, line 3: a line gone with nothing to write instead') ''
        Write-Scratch $repo $changed ($reason + '  write: Zap cell B2.')
        Test-Run 'what to write instead, under no line gone, fails' $repo @() 1 @('scripts/spellings_changed.txt, line 3: a ''write:'' line under no line gone') ''
        Write-Scratch $repo $program ($shipped.Replace("Stamp cell B2.`n", ''))
        Write-Scratch $repo $changed ($reason + $gone)
        Test-Run 'what to write instead is a line of the program as it stands, or the row fails' $repo @() 1 @('FAIL: 1 problem(s)', 'scripts/spellings_changed.txt, line 4 names what to write instead, and scripts/instructions.txt holds no such line: Zap cell B2.') ''
        Write-Scratch $repo $program ($shipped + "`nZap cell B2.")
        Test-Run 'a line written down as gone and still there fails' $repo @() 1 @('FAIL: 1 problem(s)', 'line 3 accepts a change that is not there: line 3: Stamp cell B2.') ''
        Write-Scratch $repo $changed "since v0.1.0`nline 3: Stamp cell B2."
        Test-Run 'a row written down with no reason fails' $repo @() 1 @('scripts/spellings_changed.txt, line 2: a row with no reason') ''
        Write-Scratch $repo $changed ($reason + 'the house says so')
        Test-Run 'a line of the file that is no row fails, by its number' $repo @() 1 @('scripts/spellings_changed.txt, line 3 is no row the check prints: the house says so') ''
        Write-Scratch $repo $changed ("# the changes that are meant`n`n" + $reason + "(changed `"zap a1.`" (read `"zap {r:cell}`" (a)) (read `"zap {r:cell}`" (b)))`nat `"Zap cell A1. [line 2]`"`n  then: (a)`n  now:  (b)`nat any place, 4 times`n  then: (raw `"<any>`")")
        Test-Run 'rows of the other kinds are the release check''s to find, and pass here' $repo @() 0 @('OK: the corpus only grows: the 4 lines v0.1.0 shipped') 'FAIL'
        Write-Scratch $repo $changed ($reason.Replace('v0.1.0', 'v0.7.7') + $gone)
        Test-Run 'a section under a release that is no tag fails' $repo @() 1 @('FAIL: 1 problem(s)', 'has a section ''since v0.7.7'', and v0.7.7 is no release''s tag in this repository') ''
        Remove-Item -LiteralPath (Join-Path $repo $changed)

        # What CI's checkout is with no history asked for, and a folder that
        # is no repository at all.
        $shallow = Join-Path $scratch 'shallow'
        Invoke-ScratchGit @('clone', '-q', '--depth', '1', '--no-tags', ('file:///' + $repo.Replace('\', '/')), $shallow)
        Test-Run 'a clone with no history says SKIPPED and passes' $shallow @() 0 @('SKIPPED: no release''s tag') 'FAIL'
        Write-Scratch $shallow $changed "since v0.1.0`nline 3: Stamp cell B2."
        Test-Run 'the file''s shape is held where the release cannot be asked' $shallow @() 1 @('scripts/spellings_changed.txt, line 2: a row with no reason') 'SKIPPED'
        $bare = Join-Path $scratch 'bare'
        Write-Scratch $bare $program $shipped
        Test-Run 'a folder that is no repository says SKIPPED and passes' $bare @() 0 @('SKIPPED: ') 'FAIL'
    } catch {
        Write-Host "  the control stopped: $($_.Exception.Message)"
        $wrong.Add('the control itself')
    } finally {
        # git writes its objects read-only, which Remove-Item passes only by force.
        Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
    }
    if ($wrong.Count -eq 0) {
        Write-Host '=== CONTROL OK: the check passes a program that only grew and fails each way a line leaves it ==='
        exit 0
    }
    Write-Host "=== CONTROL FAILED: $($wrong.Count) of its runs did not behave as its header says ==="
    exit 1
}

# --- the check -----------------------------------------------------------------

$failures = New-Object System.Collections.Generic.List[string]

function Invoke-Git([string[]]$words) {
    return Invoke-Tool 'git' (@('-C', $Root) + $words) ''
}

# The last lines, and the exit. A reason not to ask is a pass only where
# nothing else is wrong.
function Complete-Check([string]$passed) {
    if ($failures.Count -eq 0) {
        Write-Host $passed
        exit 0
    }
    Write-Host "FAIL: $($failures.Count) problem(s)"
    foreach ($failure in $failures) { Write-Host "  - $failure" }
    Write-Host '  The corpus only grows (CO.2): a line reworded or dropped goes back as it was, and the new spelling goes in beside it.'
    Write-Host "  A spelling retired on purpose is written in $changed, under its release and its reason, with what to write instead; tools\spellings_lib.ps1 has the shape."
    exit 1
}

# The changes that are meant: the file's shape first, which needs no release.
$entries = $null
$sections = $null
$accepts = Join-Path $Root ($changed.Replace('/', [System.IO.Path]::DirectorySeparatorChar))
if (Test-Path -LiteralPath $accepts -PathType Leaf) {
    $read = Read-Changed ([System.IO.File]::ReadAllText($accepts))
    foreach ($problem in $read.Problems) { $failures.Add("$changed, $problem") }
    $sections = $read.Sections
}

# The repository, and the release.
$inside = Invoke-Git @('rev-parse', '--is-inside-work-tree')
$prefix = Invoke-Git @('rev-parse', '--show-prefix')
if ($inside.ExitCode -ne 0 -or $inside.Out.Trim() -ne 'true' -or $prefix.Out.Trim() -ne '') {
    Complete-Check "SKIPPED: $Root is not a git repository's own folder, so no release can be asked here; tools\spellings_kept.ps1 asks at a release"
}
if ($Since -eq '') {
    $described = Invoke-Git @('describe', '--tags', '--abbrev=0', '--match', 'v[0-9]*', 'HEAD')
    if ($described.ExitCode -ne 0 -or $described.Out.Trim() -eq '') {
        Complete-Check "SKIPPED: no release's tag (v<number>...) is an ancestor of HEAD in this clone, as in a clone with no history; the rule is held where the history is, and at a release by tools\spellings_kept.ps1"
    }
    $Since = $described.Out.Trim()
} else {
    $commit = Invoke-Git @('rev-parse', '--verify', '--quiet', "${Since}^{commit}")
    if ($commit.ExitCode -ne 0) {
        $failures.Add("$Since names no commit of this repository")
        Complete-Check ''
    }
}
if ($null -ne $sections) {
    if ($sections.ContainsKey($Since)) { $entries = $sections[$Since] }
    # A section is a release's. One that names no tag of this repository
    # accepts nothing at any release: a slip of the hand, said here.
    foreach ($tag in $sections.Keys) {
        $known = Invoke-Git @('rev-parse', '--verify', '--quiet', "refs/tags/${tag}^{commit}")
        if ($known.ExitCode -ne 0) { $failures.Add("$changed has a section 'since $tag', and $tag is no release's tag in this repository") }
    }
}

# The program the release shipped, and this tree's.
$there = Invoke-Git @('cat-file', '-e', "${Since}:$program")
if ($there.ExitCode -ne 0) {
    Complete-Check "OK: $Since shipped no $program, so there is no line to keep"
}
$then = Invoke-Git @('cat-file', 'blob', "${Since}:$program")
if ($then.ExitCode -ne 0) {
    $failures.Add("git could not read $program at ${Since}: $($then.Err.Trim())")
    Complete-Check ''
}
$here = Join-Path $Root ($program.Replace('/', [System.IO.Path]::DirectorySeparatorChar))
if (-not (Test-Path -LiteralPath $here -PathType Leaf)) {
    $failures.Add("this tree has no $program, and every line $Since shipped in it is gone")
    Complete-Check ''
}

$found = Compare-CorpusLines $then.Out ([System.IO.File]::ReadAllText($here)) $entries
if ($found.Then -eq 0) {
    Complete-Check "OK: the $program that $Since shipped says nothing, so there is no line to keep"
}
for ($i = 0; $i -lt $found.Open.Count -and $i -lt $linesShown; $i++) {
    $gone = $found.Open[$i]
    $failures.Add("line $($gone.Line) of the program $Since shipped is gone from ${program}: $($gone.Text)")
}
if ($found.Open.Count -gt $linesShown) { $failures.Add("... and $($found.Open.Count - $linesShown) more lines of it are gone") }
foreach ($unfound in (Get-Unfound $entries @('line'))) { $failures.Add("$changed, $unfound") }
# A line gone names what to write instead (CO.1), and that is a line of the
# program as it stands.
foreach ($unwritten in (Get-Unwritten $entries ([System.IO.File]::ReadAllText($here)) $program)) { $failures.Add("$changed, $unwritten") }

$kept = $found.Then - $found.Gone.Count
$words = "the $($found.Then) lines $Since shipped in $program are each still there"
if ($found.Accepted -gt 0) { $words = "of the $($found.Then) lines $Since shipped in $program, $kept are still there and $($found.Accepted) gone on purpose, by $changed" }
$more = $found.Now - $kept
if ($more -gt 0) { $words += ", with $more more" }
Complete-Check "OK: the corpus only grows: $words"
