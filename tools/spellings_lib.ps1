<#
spellings_lib.ps1 - what tools\spellings_kept.ps1 and
tools\check_corpus_grows.ps1 share. Dot-sourced by both and never run on its
own: it defines functions and does nothing else.

A PROGRAM RUN (Invoke-Tool). By .NET's process and never the shell's
redirection, which under Windows PowerShell 5.1 turns a line of standard
error into an error and writes a redirected file as UTF-16.

THE LINES OF A PROGRAM (Get-SaidLines, Get-Unpaired, Compare-CorpusLines).
The corpus only grows: every line of the program a release shipped that says
something, a comment (#) and an empty line aside, is in the program still.
Each line is paired with one of the same text, character for character, so
a sentence said twice is there twice. The rule is written here once, and
both scripts say what it found in their own words.

THE CHANGES THAT ARE MEANT (Read-Changed, Find-Accepted, Get-Unfound,
Get-Unwritten, Format-Section).
SD-4 promises that a shipped spelling keeps its meaning, and
tools\spellings_kept.ps1 fails on every row that says one did not. A change
that is meant is written in scripts\spellings_changed.txt, and then it fails
nothing and is printed as accepted, with its reason. The file is made of the
rows the script prints, which it writes out whole into a file named for them
(-RowsTo), a section for a person to finish:

  since v0.15.0                    the release the rows below are a
                                   comparison with; a section a release
  because <one line>               why, for every row down to the next
                                   `because`; a row with none is refused
  (changed "<sentence>" ...)       a sentence of a phrasebook, as the door
  (lost "<sentence>" ...)          prints its row
  at "<sentence> [line N]"         a place in the corpus's translation, and
    then: <row>                    under it a row the release wrote that is
    now:  <row>                    written no longer, or one that is new
  at any place, 144 times          a row at any place, that many times and
    then: <row with <any> in it>   no other number; <any> stands for any
                                   run of characters
  line 199: <the line>             a line of the program gone from it, and
    write: <a sentence>            under it what to write instead: a line of
                                   the program as it stands

A row is accepted where a row of the file under the release compared is the
same row, character for character: the same kind, the same place, the same
text. Nothing is accepted by a sentence's name alone, so a sentence accepted
to write one thing and writing another by the release is not accepted. And
the file is held too: a row it accepts that the comparison did not find, or
found another number of times, is a problem of its own, so the file says
what changed and nothing more. Only the section of the release compared
counts: a section stays when its release is past, as the record of what that
release changed on purpose.

A line gone names what takes its place. CO.1 promises that a spelling
retired is refused with what to write instead, and this row is where a
release writes that down: a `line` row with no `write:` under it is refused,
and so is a `write:` whose sentence is no line of the program as it stands.
The corpus only grows, so the spelling that takes a retired one's place goes
into it, and the treaty's first oracle then holds what it translates to.
And tools\spellings_kept.ps1 reads the release's program with that sentence
in the line's place, which is the promise itself: write this instead, and
the program says what it said.

An empty line and a line that starts with # are no rows. Every other line
that is none of the above is refused by its number, and so are a `because`
with no reason after it and a `write:` with no sentence, which is how the
section -RowsTo writes stands until a person has finished it.
#>

# --- a program run: its exit code, what it printed and what it complained of --
# With -saveTo, standard output goes to that file byte for byte.

function Format-Arg([string]$word) {
    if ($word -ne '' -and $word -notmatch '[\s"]') { return $word }
    $held = $word -replace '(\\*)"', '$1$1\"'
    $held = $held -replace '(\\+)$', '$1$1'
    return '"' + $held + '"'
}

function Invoke-Tool([string]$exe, [string[]]$words, [string]$saveTo) {
    $plain = New-Object System.Text.UTF8Encoding($false)
    $start = New-Object System.Diagnostics.ProcessStartInfo
    $start.FileName = $exe
    $start.Arguments = (@($words | ForEach-Object { Format-Arg $_ }) -join ' ')
    $start.UseShellExecute = $false
    $start.CreateNoWindow = $true
    $start.RedirectStandardOutput = $true
    $start.RedirectStandardError = $true
    $start.StandardOutputEncoding = $plain
    $start.StandardErrorEncoding = $plain
    $run = New-Object System.Diagnostics.Process
    $run.StartInfo = $start
    try { $null = $run.Start() } catch { return @{ ExitCode = -1; Out = ''; Err = "$exe did not start: $($_.Exception.Message)" } }
    $complaint = $run.StandardError.ReadToEndAsync()
    $out = ''
    if ($saveTo) {
        $file = [System.IO.File]::Create($saveTo)
        try { $run.StandardOutput.BaseStream.CopyTo($file) } finally { $file.Dispose() }
    } else {
        $out = $run.StandardOutput.ReadToEnd()
    }
    $run.WaitForExit()
    $err = $complaint.Result
    $code = $run.ExitCode
    $run.Dispose()
    return @{ ExitCode = $code; Out = $out; Err = $err }
}

function Get-Lines([string]$text) {
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($line in (($text -replace "`r`n", "`n") -split "`n")) { $lines.Add($line) }
    while ($lines.Count -gt 0 -and $lines[$lines.Count - 1] -eq '') { $lines.RemoveAt($lines.Count - 1) }
    return ,$lines
}

# --- the lines of a program ----------------------------------------------------

# The texts of one list that the other does not hold, by their places in it.
# Each is paired with one of the same text, character for character, and
# these are the ones left over.
function Get-Unpaired($texts, $others) {
    $have = New-Object 'System.Collections.Generic.Dictionary[string,int]'
    foreach ($text in $others) {
        if ($have.ContainsKey($text)) { $have[$text] = $have[$text] + 1 } else { $have[$text] = 1 }
    }
    $left = New-Object System.Collections.Generic.List[int]
    for ($i = 0; $i -lt $texts.Count; $i++) {
        $text = $texts[$i]
        if ($have.ContainsKey($text) -and $have[$text] -gt 0) { $have[$text] = $have[$text] - 1 } else { $left.Add($i) }
    }
    return ,$left
}

# The lines of a program that say something, a comment (#) and an empty line
# aside: each trimmed, with its line's number.
function Get-SaidLines([string]$text) {
    $found = New-Object System.Collections.ArrayList
    $number = 0
    foreach ($line in (Get-Lines ($text.TrimStart([char]0xFEFF)))) {
        $number++
        $said = $line.Trim()
        if ($said -eq '' -or $said.StartsWith('#')) { continue }
        $null = $found.Add(@{ Line = $number; Text = $said })
    }
    return ,$found
}

# --- the changes that are meant ------------------------------------------------

# The file read: @{ Sections; Problems }. A section is a release's tag and its
# rows in the order written, each @{ Kind; Text; Place; Any; Times; Pattern;
# Reason; Line; Hits }. Kind is `sentence`, `then`, `now` or `line`; Place is
# the place a `then` or a `now` stands under, and Any says it stands under
# `at any place`, Times how often, Pattern its text as a pattern. A `line`
# row also holds what its `write:` line says to write instead, and that
# line's number: Write, WriteLine. A problem is a line that is no row, or a
# row with something missing, by its number.
function Read-Changed([string]$text) {
    $read = @{
        Sections = (New-Object 'System.Collections.Generic.Dictionary[string,object]')
        Problems = (New-Object System.Collections.Generic.List[string])
    }
    $tag = ''
    $reason = ''
    # A `because` with no reason after it is one problem, its own, and not one
    # more for every row under it.
    $unreasoned = $false
    $place = $null
    # The row a `write:` line would stand under.
    $last = $null
    $number = 0
    foreach ($raw in (Get-Lines ($text.TrimStart([char]0xFEFF)))) {
        $number++
        $line = $raw.Trim()
        if ($line -eq '' -or $line.StartsWith('#')) { continue }
        if ($line -cmatch '^since\s+(\S+)$') {
            $tag = $Matches[1]
            $reason = ''
            $unreasoned = $false
            $place = $null
            $last = $null
            if ($read.Sections.ContainsKey($tag)) { $read.Problems.Add("line ${number}: a second section for $tag, where a release has one") }
            else { $read.Sections[$tag] = New-Object System.Collections.ArrayList }
            continue
        }
        if ($line -ceq 'because') {
            $reason = ''
            $unreasoned = $true
            $place = $null
            $last = $null
            $read.Problems.Add("line ${number}: a 'because' line gives no reason - say after it why the rows under it changed")
            continue
        }
        if ($line -cmatch '^because\s+(\S.*)$') {
            $reason = $Matches[1]
            $unreasoned = $false
            $place = $null
            $last = $null
            continue
        }
        if ($line -cmatch '^at any place, (\d+) times?$') {
            $place = @{ Any = $true; Text = ''; Times = [int]$Matches[1] }
            $last = $null
            if ($place.Times -lt 1) { $read.Problems.Add("line ${number}: a row accepted no times is no row") }
            continue
        }
        if ($line -cmatch '^at\s+(\S.*)$') {
            $place = @{ Any = $false; Text = $Matches[1]; Times = 0 }
            $last = $null
            continue
        }
        if ($line -cmatch '^write:\s*(.*)$') {
            $instead = $Matches[1]
            if ($null -eq $last -or $last.Kind -cne 'line') {
                $read.Problems.Add("line ${number}: a 'write:' line under no line gone - it stands under a 'line N:' row and says what to write instead")
            } elseif ($last.WriteLine -gt 0) {
                $read.Problems.Add("line ${number}: a second 'write:' line under one line gone")
            } else {
                $last.WriteLine = $number
                $last.Write = $instead
                if ($instead -eq '') { $read.Problems.Add("line ${number}: a 'write:' line names no sentence - say after it what to write instead of the line gone") }
            }
            continue
        }
        $entry = $null
        if ($line -cmatch '^(then|now):\s*(\S.*)$') {
            if ($null -eq $place) {
                $last = $null
                $read.Problems.Add("line ${number}: a row with no place over it - an 'at' line says where it stands")
                continue
            }
            $entry = @{ Kind = $Matches[1]; Text = $Matches[2]; Place = $place.Text; Any = $place.Any; Times = $place.Times; Pattern = $null }
            if ($place.Any) {
                $parts = @($entry.Text -csplit '<any>' | ForEach-Object { [regex]::Escape($_) })
                $entry.Pattern = New-Object System.Text.RegularExpressions.Regex ('^' + ($parts -join '.*') + '$')
            }
        } elseif ($line -cmatch '^line (\d+):\s*(\S.*)$') {
            $entry = @{ Kind = 'line'; Text = "line $([int]$Matches[1]): $($Matches[2])"; Place = ''; Any = $false; Times = 0; Pattern = $null; Number = [int]$Matches[1]; Said = $Matches[2]; Write = ''; WriteLine = 0 }
        } elseif ($line.StartsWith('(changed ') -or $line.StartsWith('(lost ')) {
            $entry = @{ Kind = 'sentence'; Text = $line; Place = ''; Any = $false; Times = 0; Pattern = $null }
        } else {
            $last = $null
            $shown = if ($line.Length -gt 60) { $line.Substring(0, 60) + ' ...' } else { $line }
            $read.Problems.Add("line ${number} is no row the check prints: $shown")
            continue
        }
        # A `write:` line stands under this row, kept or not.
        $last = $entry
        $entry.Line = $number
        if ($tag -eq '') {
            $read.Problems.Add("line ${number}: a row under no release - a 'since <tag>' line says which it is compared with")
            continue
        }
        if ($reason -eq '') {
            if (-not $unreasoned) { $read.Problems.Add("line ${number}: a row with no reason - a 'because' line stands over every row accepted") }
            continue
        }
        $entry.Reason = $reason
        $entry.Hits = 0
        $null = $read.Sections[$tag].Add($entry)
    }
    # A line gone names what takes its place (CO.1: "write X instead").
    foreach ($section in $read.Sections.Values) {
        foreach ($entry in $section) {
            if ($entry.Kind -ceq 'line' -and $entry.WriteLine -eq 0) {
                $read.Problems.Add("line $($entry.Line): a line gone with nothing to write instead - a 'write:' line under it names the sentence that takes its place")
            }
        }
    }
    return $read
}

# The row of a section that accepts what a comparison found, counted as
# found; or nothing. A row at its own place before a row at any place.
function Find-Accepted($entries, [string]$kind, [string]$place, [string]$text) {
    if ($null -eq $entries) { return $null }
    foreach ($entry in $entries) {
        if ($entry.Any -or $entry.Kind -cne $kind) { continue }
        if ([string]::Equals($entry.Place, $place, [System.StringComparison]::Ordinal) -and [string]::Equals($entry.Text, $text, [System.StringComparison]::Ordinal)) {
            $entry.Hits = $entry.Hits + 1
            return $entry
        }
    }
    foreach ($entry in $entries) {
        if (-not $entry.Any -or $entry.Kind -cne $kind) { continue }
        if ($entry.Pattern.IsMatch($text)) {
            $entry.Hits = $entry.Hits + 1
            return $entry
        }
    }
    return $null
}

# A number of times as it is said.
function Format-Times([int]$count) {
    if ($count -eq 1) { return '1 time' }
    return "$count times"
}

# A row of the file as it is said in a line of output: a row of a
# translation with its place before it.
function Format-Entry($entry) {
    $said = $entry.Text
    if ($entry.Kind -ceq 'then' -or $entry.Kind -ceq 'now') {
        $where = if ($entry.Any) { "any place, $(Format-Times $entry.Times)" } else { $entry.Place }
        $said = "at $where, $($entry.Kind): $($entry.Text)"
    }
    if ($said.Length -gt 140) { $said = $said.Substring(0, 140) + ' ...' }
    # A line gone, with what to write instead.
    if ($entry.Kind -ceq 'line' -and $entry.Write -ne '') { $said += " Write instead: $($entry.Write)" }
    return $said
}

# The rows of a section the comparisons did not find as the file says, of the
# kinds named: one a line each, by the file's line.
function Get-Unfound($entries, [string[]]$kinds) {
    $unfound = New-Object System.Collections.Generic.List[string]
    if ($null -eq $entries) { return ,$unfound }
    foreach ($entry in $entries) {
        if ($kinds -cnotcontains $entry.Kind) { continue }
        if ($entry.Any) {
            if ($entry.Hits -ne $entry.Times) {
                $found = switch ($entry.Hits) { 0 { 'was not found' } 1 { 'was found once' } default { "was found $($entry.Hits) times" } }
                $unfound.Add("line $($entry.Line) accepts a row $(Format-Times $entry.Times) and it ${found}: $(Format-Entry $entry)")
            }
        } elseif ($entry.Hits -eq 0) {
            $unfound.Add("line $($entry.Line) accepts a change that is not there: $(Format-Entry $entry)")
        }
    }
    return ,$unfound
}

# What each line gone on purpose says to write instead, held to the program as
# it stands: a line of it that says something, character for character. One
# problem a sentence that is none, by the number of its `write:` line.
function Get-Unwritten($entries, [string]$nowText, [string]$program) {
    $unwritten = New-Object System.Collections.Generic.List[string]
    if ($null -eq $entries) { return ,$unwritten }
    $said = New-Object 'System.Collections.Generic.Dictionary[string,bool]'
    foreach ($line in (Get-SaidLines $nowText)) { $said[$line.Text] = $true }
    foreach ($entry in $entries) {
        if ($entry.Kind -cne 'line' -or $entry.Write -eq '') { continue }
        if (-not $said.ContainsKey($entry.Write)) { $unwritten.Add("line $($entry.WriteLine) names what to write instead, and $program holds no such line: $($entry.Write)") }
    }
    return ,$unwritten
}

# A section of the file written for a person to finish: the rows a run left
# open, in the shapes Read-Changed reads. The sentences as the door printed
# them; the rows of a translation under their places, each `then: <row>` or
# `now:  <row>`; and the lines gone, each @{ Line; Text }. The reason is left
# for the person, and what to write instead of each line gone: the reader
# refuses the section until both are given.
function Format-Section([string]$tag, $sentences, $places, $rowsAt, $gone) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("since $tag")
    $lines.Add('because')
    foreach ($row in $sentences) { $lines.Add($row) }
    foreach ($place in $places) {
        $lines.Add("at $place")
        foreach ($row in $rowsAt[$place]) { $lines.Add("  $row") }
    }
    foreach ($line in $gone) {
        $lines.Add("line $($line.Line): $($line.Text)")
        $lines.Add('  write:')
    }
    return ,$lines
}

# The lines rule: @{ Then; Now; Gone; Open; Accepted }. Gone is every line of
# the older program the newer does not hold, each @{ Line; Text; Entry }, and
# Open those of them no row of the section accepts.
function Compare-CorpusLines([string]$thenText, [string]$nowText, $entries) {
    $wasLines = Get-SaidLines $thenText
    $isLines = Get-SaidLines $nowText
    $wasTexts = New-Object System.Collections.Generic.List[string]
    $isTexts = New-Object System.Collections.Generic.List[string]
    foreach ($line in $wasLines) { $wasTexts.Add($line.Text) }
    foreach ($line in $isLines) { $isTexts.Add($line.Text) }
    $found = @{
        Then = $wasTexts.Count
        Now = $isTexts.Count
        Gone = (New-Object System.Collections.ArrayList)
        Open = (New-Object System.Collections.ArrayList)
        Accepted = 0
    }
    foreach ($i in (Get-Unpaired $wasTexts $isTexts)) {
        $line = $wasLines[$i]
        $gone = @{ Line = $line.Line; Text = $line.Text; Entry = (Find-Accepted $entries 'line' '' "line $($line.Line): $($line.Text)") }
        $null = $found.Gone.Add($gone)
        if ($null -eq $gone.Entry) { $null = $found.Open.Add($gone) } else { $found.Accepted = $found.Accepted + 1 }
    }
    return $found
}
