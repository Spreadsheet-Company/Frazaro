<#
check_git_reader.ps1 - git, asked what changed in a workbook, answers with the
door's rows, whatever the workbooks are.

WHY: `frazaro diff --git` and `frazaro reflect --git` (PORT.19, slice 1) are
read by git and not by a person, and git is strict in ways no test of the door
alone can see. It writes its own arguments after the command, seven for a
change and nine for a rename; it names a file that is not there by the null
file; and a reader that exits with anything but 0 ends the whole `git diff`,
every other file's answer with it. So this check asks git.

WHAT IT RUNS: a scratch repository of two commits made from the fixtures of
scripts/reflect and scripts/build, with the two settings cli/README.md gives,
and then git's own commands over it. The second commit

  changes   close.xlsx     two rows put in and one taken out (oracle 9's pair)
  removes   gone.xlsx
  spoils    locked.xlsx    now a text with a workbook's name
  repacks   look.xlsx      the same cells, and a part no row speaks of
  adds      new.xlsx       whose first text holds a terminal's command, a
                           line's break and a mark that turns the line
  renames   old.xlsx       to renamed.xlsx, its contents as they were

and each is asked for by name: `git diff` (the rows, whole, and exit 0), the
history in one command, a change not committed, the line reader that
`git diff --no-ext-diff`, `git blame` and `git log -S` use.

NOTHING OF THE PERSON'S IS READ OR WRITTEN: the repository stands in the
temporary folder and is removed, git's own settings for the person and the
machine are set aside for the run, and nothing is fetched or pushed.

-Control proves the check on doors that are wrong in one way each, a shell
script git runs in place of the door: one that exits 1 at a refusal, one that
says nothing where only a look changed, one that prints a control character
as it is, one that names git's temporary copy, and one that leaves a rename
unsaid. Each must fail, at the case named.

House style (tools/check_*.ps1): PowerShell 5.1, host-free, no Excel, no COM,
no network; exit 0 clean, exit 1 with every problem named. With no built door,
or no git, it says SKIPPED and exits 0; CI always has both.

Usage:  powershell -File tools\check_git_reader.ps1
        powershell -File tools\check_git_reader.ps1 -Impl C:\path\to\frazaro.exe
        powershell -File tools\check_git_reader.ps1 -Control
#>
param(
    [string]$Impl = '',
    [switch]$Control
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
Add-Type -AssemblyName System.IO.Compression
$utf8 = New-Object System.Text.UTF8Encoding($false)
$esc = [string][char]27

if ($Impl -eq '') {
    foreach ($candidate in @('target/debug/frazaro.exe', 'target/release/frazaro.exe', 'target/debug/frazaro', 'target/release/frazaro')) {
        $p = Join-Path $repoRoot $candidate
        if (Test-Path $p) { $Impl = $p; break }
    }
}
if ($Impl -eq '' -or -not (Test-Path $Impl)) {
    Write-Output '  SKIPPED: no built door at target/debug/frazaro.exe or target/release/frazaro.exe (cargo build --workspace writes it; CI always has it)'
    exit 0
}
if ($null -eq (Get-Command git -ErrorAction SilentlyContinue)) {
    Write-Output '  SKIPPED: no git on the path'
    exit 0
}
$Impl = (Resolve-Path $Impl).Path -replace '\\', '/'
$ErrorActionPreference = 'Continue'
$answer = & $Impl diff --git a-path-a-merge-left 2>$null
$ErrorActionPreference = 'Stop'
if ([string]$answer -cne '(file-unmerged "a-path-a-merge-left")') {
    Write-Output "=== CHECK: the door at $Impl does not answer --git; if it is older than the tree, build it again (cargo build --workspace) ==="
    exit 1
}

$tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('frazaro_git_reader_' + [System.IO.Path]::GetRandomFileName())
$repo = Join-Path $tmp 'books'

# A copy of a workbook with one part's text changed, or a part put in.
function Copy-Workbook([string]$from, [string]$to, [string]$part, [string]$old, [string]$new) {
    Copy-Item (Join-Path $repoRoot $from) $to
    if ($part -eq '') { return }
    $fs = [System.IO.File]::Open($to, [System.IO.FileMode]::Open)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Update)
        try {
            $text = $new
            $entry = $zip.GetEntry($part)
            if ($null -ne $entry) {
                $r = New-Object System.IO.StreamReader($entry.Open(), $utf8)
                $text = $r.ReadToEnd(); $r.Dispose()
                if (-not $text.Contains($old)) { throw "$from holds no $old in $part" }
                $text = $text.Replace($old, $new)
                $entry.Delete()
            }
            $entry = $zip.CreateEntry($part)
            $entry.LastWriteTime = New-Object DateTimeOffset(2026, 12, 17, 0, 0, 0, [TimeSpan]::Zero)
            $w = New-Object System.IO.StreamWriter($entry.Open(), $utf8)
            $w.Write($text); $w.Dispose()
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}

# Git in the scratch repository: its exit code and its lines.
function Invoke-Git([string[]]$words) {
    $old = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        $global:LASTEXITCODE = 0
        $lines = & git -C $repo --no-pager @words 2>$null
        $code = $LASTEXITCODE
    } finally { $ErrorActionPreference = $old }
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($l in @($lines)) { if ($null -ne $l) { $out.Add([string]$l) } }
    return @{ ExitCode = [int]$code; Lines = $out }
}

function New-Repository() {
    New-Item -ItemType Directory -Path $repo -Force | Out-Null
    $r = Invoke-Git @('init', '-q')
    if ($r.ExitCode -ne 0) { throw 'git init failed in the scratch folder' }
    $at = { param($name) Join-Path $repo $name }
    [System.IO.File]::WriteAllText((& $at '.gitattributes'), "*.xlsx diff=workbook`n", $utf8)
    Copy-Workbook 'scripts/reflect/ledger.xlsx' (& $at 'close.xlsx') ''
    Copy-Workbook 'scripts/build/model.xlsx' (& $at 'gone.xlsx') ''
    Copy-Workbook 'scripts/reflect/ledger.xlsx' (& $at 'locked.xlsx') ''
    Copy-Workbook 'scripts/reflect/ledger.xlsx' (& $at 'look.xlsx') ''
    Copy-Workbook 'scripts/reflect/fixture.xlsx' (& $at 'old.xlsx') ''
    Save-Commit 'first' '2026-08-31T12:00:00Z'
    foreach ($n in @('close.xlsx', 'gone.xlsx', 'locked.xlsx', 'look.xlsx')) { Remove-Item (& $at $n) }
    Copy-Workbook 'scripts/reflect/ledger_rows.xlsx' (& $at 'close.xlsx') ''
    [System.IO.File]::WriteAllText((& $at 'locked.xlsx'), 'not a workbook', $utf8)
    Copy-Workbook 'scripts/reflect/ledger.xlsx' (& $at 'look.xlsx') 'xl/theme/theme1.xml' '' '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Dusk"/>'
    Copy-Workbook 'scripts/reflect/ledger.xlsx' (& $at 'new.xlsx') 'xl/worksheets/sheet1.xml' '<t>pens</t>' '<t>_x001B_[31mred_x000A_next_x202E_</t>'
    Move-Item (& $at 'old.xlsx') (& $at 'renamed.xlsx')
    Save-Commit 'second' '2026-09-30T12:00:00Z'
}

function Save-Commit([string]$words, [string]$when) {
    $env:GIT_AUTHOR_DATE = $when; $env:GIT_COMMITTER_DATE = $when
    $r = Invoke-Git @('add', '-A')
    if ($r.ExitCode -ne 0) { throw 'git add failed in the scratch folder' }
    $r = Invoke-Git @('-c', 'user.name=Frazaro check', '-c', 'user.email=check@example.invalid', '-c', 'commit.gpgsign=false', 'commit', '-q', '-m', $words)
    if ($r.ExitCode -ne 0) { throw 'git commit failed in the scratch folder' }
}

# The two settings of cli/README.md, written as git keeps them, so that no
# quote passes through a shell of this script's.
function Set-Reader([string]$door) {
    $config = Join-Path $repo '.git/config'
    $text = [System.IO.File]::ReadAllText($config)
    $at = $text.IndexOf('[diff "workbook"]')
    if ($at -ge 0) { $text = $text.Substring(0, $at) }
    $q = $door -replace '"', '\"'
    # The history's format beside them, since Windows PowerShell 5.1 drops the
    # quotes of an argument.
    $text = $text.TrimEnd() + "`n" + '[diff "workbook"]' + "`n`tcommand = $q diff --git`n`ttextconv = $q reflect --git`n" + '[pretty]' + "`n`tfacts = " + '"tformat:(commit \"%h\" \"%as\")"' + "`n"
    [System.IO.File]::WriteAllText($config, $text, $utf8)
}

# Every case asked of git: the problems, each begun with its case's name.
function Measure-Reader() {
    $problems = New-Object System.Collections.Generic.List[string]
    $hold = {
        param([string]$case, $got, [string[]]$want)
        for ($i = 0; $i -lt [Math]::Max($got.Count, $want.Count); $i++) {
            $g = if ($i -lt $got.Count) { $got[$i] } else { '(no line)' }
            $w = if ($i -lt $want.Count) { $want[$i] } else { '(no line)' }
            if ($g -cne $w) { $problems.Add("${case}: line $($i + 1) is $g and not $w"); return }
        }
    }
    # The ids are git's own to say.
    $id = { param([string]$at) (Invoke-Git @('rev-parse', $at)).Lines[0] }
    $file = { param([string]$path, [string]$old, [string]$new) '(file "' + $path + '" "' + $old + '" "' + $new + '")' }
    $golden = { param([string]$name) @([System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts/reflect/$name")) -split "`r?`n" | Where-Object { $_ -ne '' }) }

    $cases = @(
        @{ Name = 'change'; Path = 'close.xlsx'; Want = @(& $file 'close.xlsx' (& $id 'HEAD~1:close.xlsx') (& $id 'HEAD:close.xlsx')) + (& $golden 'ledger_rows_diff.vla') },
        @{ Name = 'removed'; Path = 'gone.xlsx'; Want = @((& $file 'gone.xlsx' (& $id 'HEAD~1:gone.xlsx') '.'), '(workbook-removed)') },
        @{ Name = 'refused'; Path = 'locked.xlsx'; Want = @((& $file 'locked.xlsx' (& $id 'HEAD~1:locked.xlsx') (& $id 'HEAD:locked.xlsx')), '(refused "locked.xlsx" "the new locked.xlsx is not a workbook frazaro reflect can read: it has no end-of-central-directory record, so it is not a zip archive.")') },
        @{ Name = 'look'; Path = 'look.xlsx'; Want = @((& $file 'look.xlsx' (& $id 'HEAD~1:look.xlsx') (& $id 'HEAD:look.xlsx')), '(changed-elsewhere "look.xlsx")') },
        @{ Name = 'added'; Path = 'new.xlsx'; Want = @((& $file 'new.xlsx' '.' (& $id 'HEAD:new.xlsx')), '(workbook-added)') },
        @{ Name = 'renamed'; Path = 'renamed.xlsx'; Want = @((& $file 'renamed.xlsx' (& $id 'HEAD~1:old.xlsx') (& $id 'HEAD:renamed.xlsx')), '(file-renamed "old.xlsx" "renamed.xlsx")') }
    )
    $all = New-Object System.Collections.Generic.List[string]
    foreach ($c in $cases) { foreach ($l in $c.Want) { $all.Add($l) } }

    # `git diff`, whole: a rename git finds is told as one, every file answered.
    $r = Invoke-Git @('diff', '-M', 'HEAD~1', 'HEAD')
    if ($r.ExitCode -ne 0) { $problems.Add("exit: git diff exited $($r.ExitCode), so a reader failed and the answer stopped") }
    $starts = @{}; $now = ''
    foreach ($l in $r.Lines) {
        $m = [regex]::Match($l, '^\(file "([^"]*)" ')
        if ($m.Success) { $now = $m.Groups[1].Value; $starts[$now] = New-Object System.Collections.Generic.List[string] }
        if ($now -ne '') { $starts[$now].Add($l) }
    }
    foreach ($c in $cases) {
        if (-not $starts.ContainsKey($c.Path)) { $problems.Add("$($c.Name): no row begins $($c.Path)"); continue }
        & $hold $c.Name $starts[$c.Path] $c.Want
    }
    & $hold 'whole' $r.Lines $all.ToArray()

    # The history, one command, oldest first.
    $r = Invoke-Git @('log', '-p', '--ext-diff', '--reverse', '--format=facts', '--', 'close.xlsx')
    $h = @('HEAD~1', 'HEAD' | ForEach-Object { (Invoke-Git @('rev-parse', '--short', $_)).Lines[0] })
    $want = @("(commit `"$($h[0])`" `"2026-08-31`")", (& $file 'close.xlsx' '.' (& $id 'HEAD~1:close.xlsx')), '(workbook-added)', "(commit `"$($h[1])`" `"2026-09-30`")") + $cases[0].Want
    & $hold 'history' @($r.Lines | Where-Object { $_ -ne '' }) $want

    # A change not committed: git gives the file itself, and no id.
    Copy-Item (Join-Path $repoRoot 'scripts/reflect/ledger_columns.xlsx') (Join-Path $repo 'look.xlsx') -Force
    $r = Invoke-Git @('diff', '--', 'look.xlsx')
    & $hold 'uncommitted' $r.Lines (@(& $file 'look.xlsx' (& $id 'HEAD:look.xlsx') ('0' * 40)) + (& $golden 'ledger_columns_diff.vla'))
    Invoke-Git @('checkout', '-q', '--', 'look.xlsx') | Out-Null

    # The line reader, for the commands that want a text to compare.
    $r = Invoke-Git @('diff', '--no-ext-diff', 'HEAD~1', 'HEAD')
    if ($r.ExitCode -ne 0) { $problems.Add("lines: git diff by lines exited $($r.ExitCode)") }
    foreach ($w in @('+(cell "Ledger" "A6" "freight")', '+(cell "Ledger" "A2" "_x001B_[31mred_x000A_next_x202E_")')) {
        if (-not $r.Lines.Contains($w)) { $problems.Add("lines: git diff by lines has no line $w") }
    }
    if (@($r.Lines | Where-Object { $_ -match '^\+\(refused "[^"/\\]*locked\.xlsx" "[^"/\\]*locked\.xlsx is not a workbook' }).Count -ne 1) { $problems.Add('lines: the workbook that does not read is not said in a line of its own') }
    if (@($r.Lines | Where-Object { $_.Contains($esc) -or $_.Contains([string][char]0x202E) }).Count -ne 0) { $problems.Add("lines: a control character reached the output") }
    $r = Invoke-Git @('blame', '-s', 'close.xlsx')
    if (@($r.Lines | Where-Object { $_ -like "$($h[1].Substring(0, 7))*(formula `"Ledger`" `"D10`" `"=B10*C10`"*" }).Count -ne 1) { $problems.Add('blame: git blame does not say which commit wrote the formula at D10') }
    $r = Invoke-Git @('log', '--format=%s', '-S=B13*C13', '--textconv', '--', 'close.xlsx')
    if ($r.Lines.Count -ne 0) { $problems.Add('search: a formula that never stood was found') }
    $r = Invoke-Git @('log', '--format=%s', '-Sfreight', '--textconv', '--', 'close.xlsx')
    & $hold 'search' $r.Lines @('second')
    return ,$problems
}

$kept = @{}
$names = @('GIT_CONFIG_GLOBAL', 'GIT_CONFIG_NOSYSTEM', 'GIT_DIR', 'GIT_WORK_TREE', 'GIT_INDEX_FILE', 'GIT_AUTHOR_DATE', 'GIT_COMMITTER_DATE', 'GIT_EXTERNAL_DIFF', 'GIT_PAGER')
# A variable is taken away by Remove-Item, never by SetEnvironmentVariable(name,
# $null): under PowerShell 7 that leaves it in a child's environment as the
# empty string, and git refuses an empty GIT_DIR ("The empty string is not a
# valid path"), so every git command here failed under pwsh (CI's door job,
# 2026-12-29) while Windows PowerShell 5.1 passed.
foreach ($n in $names) { $kept[$n] = [Environment]::GetEnvironmentVariable($n); Remove-Item -Path "Env:$n" -ErrorAction SilentlyContinue }
try {
    New-Item -ItemType Directory -Path $tmp | Out-Null
    $none = Join-Path $tmp 'no.gitconfig'
    [System.IO.File]::WriteAllText($none, "[core]`n`tautocrlf = false`n", $utf8)
    $env:GIT_CONFIG_GLOBAL = $none
    $env:GIT_CONFIG_NOSYSTEM = '1'
    New-Repository

    if ($Control) {
        $wrong = @(
            @{ Name = 'exits 1 at a refusal'; Fails = 'exit'; After = 'cat "$t"; if grep -q "^(refused" "$t"; then rm -f "$t"; exit 1; fi' },
            @{ Name = 'says nothing where only a look changed'; Fails = 'look'; After = 'grep -v "^(changed-elsewhere" "$t"' },
            @{ Name = 'prints a control character as it is'; Fails = 'lines'; After = 'sed "s/_x001B_/$(printf ''\033'')/" "$t"' },
            @{ Name = 'names the temporary copy'; Fails = 'change'; After = 'sed "s|^(file \"close|(file \"/tmp/git-blob-1/close|" "$t"' },
            @{ Name = 'leaves a rename unsaid'; Fails = 'renamed'; After = 'grep -v "^(file-renamed" "$t"' }
        )
        $bad = 0
        Set-Reader "`"$Impl`""
        $r = Measure-Reader
        Write-Output "control: the door itself has $($r.Count) problem(s)"
        if ($r.Count -ne 0) { $bad++; $r | ForEach-Object { Write-Output "    $_" } }
        $i = 0
        foreach ($w in $wrong) {
            $i++
            $script = Join-Path $tmp "wrong$i.sh"
            [System.IO.File]::WriteAllText($script, "t=`$(mktemp)`n`"$Impl`" `"`$@`" > `"`$t`"`n$($w.After)`nrm -f `"`$t`"`nexit 0`n", $utf8)
            Set-Reader ("sh `"" + ($script -replace '\\', '/') + "`"")
            $r = Measure-Reader
            $named = @($r | Where-Object { $_ -like "$($w.Fails): *" }).Count
            $word = if ($named -gt 0) { 'caught' } else { $bad++; 'NOT CAUGHT' }
            $first = @(@($r | Where-Object { $_ -like "$($w.Fails): *" }) + @('nothing'))[0] -replace $esc, '<ESC>'
            if ($first.Length -gt 200) { $first = $first.Substring(0, 200) + '...' }
            Write-Output "control, a door that $($w.Name): ${word}: $first"
        }
        if ($bad -eq 0) { Write-Output 'OK: the door passes every case, and each wrong door fails at its own'; exit 0 }
        Write-Output 'FAIL: the control did not behave as the header says'
        exit 1
    }

    Write-Output '=== GIT READS A WORKBOOK: ASKED BY GIT ITSELF (PORT.19 slice 1) ==='
    Set-Reader "`"$Impl`""
    $r = Measure-Reader
    if ($r.Count -eq 0) {
        Write-Output '  git diff: a change, an added, a removed, a renamed, a refused and a repacked workbook, each its rows and exit 0'
        Write-Output '  git log -p: the history of a workbook as rows; a change not committed; the lines, blame and the search'
        Write-Output ''
        Write-Output '=== CHECK: clean - git answers for every workbook, in the rows cli/README.md states ==='
        exit 0
    }
    Write-Output "=== CHECK: $($r.Count) problem(s) ==="
    $r | ForEach-Object { Write-Output ('  ' + ($_ -replace $esc, '<ESC>')) }
    exit 1
} finally {
    foreach ($n in $names) {
        if ($null -eq $kept[$n]) { Remove-Item -Path "Env:$n" -ErrorAction SilentlyContinue }
        else { Set-Item -Path "Env:$n" -Value $kept[$n] }
    }
    if (Test-Path $tmp) {
        # Git writes its objects read-only.
        Get-ChildItem $tmp -Recurse -Force -File | ForEach-Object { $_.Attributes = 'Normal' }
        Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
    }
}
