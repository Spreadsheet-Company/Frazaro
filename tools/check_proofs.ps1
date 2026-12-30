<#
check_proofs.ps1 - METAPROOF.1's ratchet: the proof corpus is well-formed,
checked without Excel.

WHY THIS EXISTS. scripts/proofs/*.vla hold proofs as forms - DATALOG
programs beside the answers they must give - and TestDatalogProofs
(VLA_Tests_Query.bas) runs them inside TestDSLs. Since PORT.18 PROLOG's
stand beside them, in prolog.vla, which the reference writes itself
(? VlaWritePrologProofs()) and TestPrologProofs runs. That run needs Excel, and
the owner at the keyboard. Much of what can go wrong with a proof, though,
is its SHAPE, and shape is text: a paren left open, two proofs sharing a
name, a row narrower than its header, a (refuses ...) naming a message id
nothing raises. Those are caught here, host-independently, before a live
run is spent finding them. It is the first thing proofs-as-data buys that
proofs-in-VBA never could: a second reader.

WHAT IS CHECKED, in every scripts/proofs/*.vla:
  1. It reads: every paren closed, every string closed, by a tokenizer that
     follows VLA.bas's own Tokenize - a ; comment runs to the end of its
     line, "..." takes \" and \\ as escapes, a raw string #"..."# takes
     none, and every other run of characters up to a paren, a space, a ;
     or a " is one atom. The reader lives in tools\proofs_lib.ps1, which
     the exporter below reads with.
  2. Every top-level form is (test-<engine> "name" clause ...), for an
     engine this corpus has a runner for (today: datalog and prolog), and
     for the engine its file is named for: datalog.vla holds
     (test-datalog ...) forms and prolog.vla (test-prolog ...) forms, as
     each runner holds its own file to its own forms.
  3. Every proof's name is a quoted string, unique in its file (compared
     without case, as the runner's own name check compares them).
  4. Every proof has exactly one (program ...) clause and exactly one
     expectation - (rows ...), (rows-in-any-order ...), (answer ...) or
     (refuses ...) - at most one (tables ...) clause (METAPROOF.4), and
     no other clause.
  5. (rows ...) and (rows-in-any-order ...): a header that is a list of
     plain cells or the word headless, then rows that are lists of plain
     cells, every row (and a list header) as wide as the first. A table
     in (tables ...) is written the same way, (name header row ...), and
     held besides to what a live Table argument is: a bare-word name no
     other table in the proof has, compared without case as DATALOG
     compares a Table's name; column names that are text, none empty and
     no two matching without case, as a keyed atom looks them up; and,
     when headless, at least one row to give it a width.
  6. (answer x): x is true or false.
  7. (refuses id): id is a message id one of src/VLA_Messages.bas's AddMsg
     rows registers.
  8. Every proof file is in the baseline below and holds at least its
     floor of proofs, so a truncated or emptied file fails here and not
     only in a live run; a new proof file is added to the baseline, with
     its floor, in the commit that adds it.
  9. METAPROOF.2: the clingo export is current. tools\proofs_lp.ps1 writes
     every answer proof as a clingo program in tools\clingo, with three
     controls; here the same translation is made again, in memory, and
     every tools\clingo\proof-*.lp must match it - none missing, none
     changed, none left over from a proof that is gone. A proof edited
     without a fresh export fails here, so the question clingo was last
     asked is always the one the corpus asks now. Each proof file also
     has a floor of proofs its export must carry (the second baseline
     below), so a translation that starts declining proofs it used to take
     fails too. clingo is an oracle for DATALOG alone: another engine's
     proofs are counted in one line and never exported.
 10. PORT.18: a (test-prolog ...) proof is held to what its runner refuses
     (PrologProofVerdict, VLA_Tests_Query.bas), so a proof edited into a
     shape the runner would call malformed fails here first. Its
     (program ...) is one text, the characters =PROLOG's first argument
     would be, and never forms: a program read into forms and written out
     again is another text. Its expectation is (rows ...), (answer ...) or
     (refuses ...): never (rows-in-any-order ...), since a PROLOG answer's
     rows come in one order, the solver's, and never (rows headless ...),
     since it always has its header row. (rows ...) comes with (kinds ...),
     what each cell of the answer is: lists of number, atom, text, compound
     and variable, each as wide as the header, one list for every row or
     one a row, and none for an answer of its header alone. (refuses id)
     comes with (says "..."), the words the refusal shows, as one text.
     And every proof says the work its run spends, (work N), a whole
     number. None of the three is a clause of a DATALOG proof.

WHAT IT DOES NOT DO: run a proof, or run clingo. Whether an answer is RIGHT
is TestDatalogProofs' question and TestPrologProofs', and - for every
DATALOG proof the translation can state - clingo's, run by the owner by
hand (tools\proofs_lp.ps1 says how).
This checks that a proof is well-formed enough to be asked, and that
clingo is being asked the current question.

House shape, per the standing convention for this project's static scans:
PowerShell 5.1, host-independent, a hardcoded and reviewable baseline,
never wired into VlaSelfTest.

Usage:  powershell -File tools\check_proofs.ps1 [-ProofsDir <dir>] [-ClingoDir <dir>]
Exit 0 clean, exit 1 with every failure listed.
#>
param(
    # Folders to read instead of scripts\proofs and tools\clingo. Their only
    # purpose is to make THIS script testable: pointed at a scratch folder
    # holding a broken copy, it must go red.
    [string]$ProofsDir = '',
    [string]$MessagesPath = '',
    [string]$ClingoDir = ''
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if ($ProofsDir -eq '') { $ProofsDir = Join-Path $root 'scripts\proofs' }
if ($MessagesPath -eq '') { $MessagesPath = Join-Path $root 'src\VLA_Messages.bas' }
if ($ClingoDir -eq '') { $ClingoDir = Join-Path $PSScriptRoot 'clingo' }

# The reader (rule 1) and the clingo translation (rule 9).
. (Join-Path $PSScriptRoot 'proofs_lib.ps1')

# --- the baseline: every proof file, and the fewest proofs it may hold ---
# 2026-09-27, METAPROOF.1: datalog.vla, sixteen proofs - TestDatalogBoundArgument's
# eleven and five of TestDatalog's refusals, moved out of VBA. 2026-09-28,
# METAPROOF.3: ninety-four - seventy-eight more moved from VLA_Tests_Query.bas.
# 2026-09-29, DATALOG.16: ninety-eight - four proofs that keep "Bob" and "bob"
# apart, in a join and in count, sum and textjoin. 2026-09-30, METAPROOF.4: a
# hundred and twenty-four - twenty-six proofs that carry their tables, for the
# twenty-nine pins that waited on a table argument. 2026-12-29, PORT.18:
# prolog.vla, eight hundred and sixteen - the reference's first writing of it,
# at the owner's pass. Its proofs are never written by hand: the floor rises
# when the writer runs again over new tests.
$floors = [ordered]@{
    'datalog.vla' = 124
    'prolog.vla'  = 816
}
# --- rule 9's baseline: every proof file, and the fewest of its proofs its
# clingo export may carry (0 for an engine clingo cannot check) ---
# 2026-09-28, METAPROOF.2: datalog.vla, eleven - every answer proof. Its five
# refusals are DATALOG's own policy, which no other lineage raises. 2026-09-28,
# METAPROOF.3: twenty-three - twelve of the seventy-eight new proofs export.
# 2026-09-29, DATALOG.16: still twenty-three - its four proofs need a quoted
# "Bob", which the translation declines. 2026-09-30, METAPROOF.4: still
# twenty-three - its twenty-six proofs each read a (tables ...) clause, which
# the translation declines. 2026-12-29, PORT.18: prolog.vla, none - clingo is
# DATALOG's second lineage alone, and no PROLOG proof is exported.
$clingoFloors = [ordered]@{
    'datalog.vla' = 23
    'prolog.vla'  = 0
}
# The engines a (test-<engine> ...) head may name: one per runner that
# exists. A proof for any other would be read by nothing. 2026-12-06,
# PORT.18: prolog, whose runner is TestPrologProofs.
$proofEngines = @('datalog', 'prolog')
$expectHeads = @('rows', 'rows-in-any-order', 'answer', 'refuses')
# Rule 10: the clauses that are a PROLOG proof's alone, and the kinds a cell
# of its answer may be (PrologKindLetter, VLA_Tests_Query.bas).
$prologClauses = @('kinds', 'says', 'work')
$prologKinds = @('number', 'atom', 'text', 'compound', 'variable')

$failures = New-Object System.Collections.Generic.List[string]

# --- the message ids VLA_Messages registers (rule 7) ----------------------
$knownIds = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
$msgSource = [IO.File]::ReadAllText($MessagesPath)
foreach ($mt in [regex]::Matches($msgSource, '(?m)^\s*AddMsg m, "([^"]+)"')) {
    [void]$knownIds.Add($mt.Groups[1].Value)
}
if ($knownIds.Count -lt 100) {
    Write-Error "Read only $($knownIds.Count) message ids from $MessagesPath - has AddMsg's shape changed? This check cannot vouch for (refuses ...) ids it cannot read."
}

# Rule 5: every cell a plain atom or string, every row as wide as the first.
function Test-ProofRows($expect, [string]$where, $fails) {
    if ($expect.Items.Count -lt 2) {
        $fails.Add("${where}: (rows ...) needs a header first - a list of names, or headless")
        return
    }
    $rowsToCheck = New-Object System.Collections.Generic.List[object]
    $hdr = $expect.Items[1]
    if ($hdr.Kind -eq 'list') {
        $rowsToCheck.Add($hdr)
    } elseif (-not ($hdr.Kind -eq 'atom' -and $hdr.Text.ToLowerInvariant() -eq 'headless')) {
        $fails.Add("${where}: a header is a list of names, or the word headless")
        return
    }
    for ($ri = 2; $ri -lt $expect.Items.Count; $ri++) {
        $rowNode = $expect.Items[$ri]
        if ($rowNode.Kind -ne 'list') {
            $fails.Add("${where}: every row is a list of cells (line $($rowNode.Line))")
            return
        }
        $rowsToCheck.Add($rowNode)
    }
    $wide = -1
    foreach ($rowNode in $rowsToCheck) {
        if ($wide -lt 0) { $wide = $rowNode.Items.Count }
        if ($rowNode.Items.Count -ne $wide) {
            $fails.Add("${where}: a row $($rowNode.Items.Count) cells wide beside one $wide wide (line $($rowNode.Line))")
            return
        }
        foreach ($cellNode in $rowNode.Items) {
            if ($cellNode.Kind -eq 'list') {
                $fails.Add("${where}: a list where a cell belongs (line $($cellNode.Line))")
                return
            }
        }
    }
    if ($wide -eq 0) { $fails.Add("${where}: a row with no cells - neither engine has a zero-width answer") }
}

# Rule 10 (PORT.18): what is a PROLOG proof's own, held to what its runner
# refuses (PrologProofVerdict, VLA_Tests_Query.bas). $own maps kinds, says
# and work to the clauses of that name the proof has; $expectNode is its one
# expectation, or $null when it states none or several, which rule 4 has
# said already.
function Test-PrologProof($programNode, $expectNode, $own, $kindWords, [string]$where, $fails) {
    foreach ($w in @($own.Keys | Sort-Object)) {
        if ($own[$w].Count -gt 1) {
            $fails.Add("${where}: a proof has at most one ($w ...) clause, this one has $($own[$w].Count)")
        }
    }
    # The program, one text: the characters =PROLOG's first argument would be.
    if ($null -ne $programNode) {
        if ($programNode.Items.Count -ne 2 -or $programNode.Items[1].Kind -ne 'str') {
            $fails.Add("${where}: (program ...) holds the clauses as one text, as =PROLOG's first argument is one (line $($programNode.Line))")
        }
    }
    # The work, on every proof.
    if ($own['work'].Count -eq 0) {
        $fails.Add("${where}: no (work N) clause - a proof says the work its run spends")
    } else {
        $workNode = $own['work'][0]
        if ($workNode.Items.Count -ne 2 -or $workNode.Items[1].Kind -ne 'atom' -or
            -not [regex]::IsMatch([string]$workNode.Items[1].Text, '^[0-9]{1,9}$')) {
            $fails.Add("${where}: (work N) holds one whole number, the work the run spends (line $($workNode.Line))")
        }
    }
    if ($null -eq $expectNode) { return }
    $expectWord = Get-ProofHeadWord $expectNode
    # (rows-in-any-order ...) is refused whole where the expectations are
    # read; what would go with it is not asked.
    if ($expectWord -ceq 'rows-in-any-order') { return }
    # (kinds ...) goes with (rows ...), and with nothing else.
    if ($expectWord -ceq 'rows') {
        if ($own['kinds'].Count -eq 0) {
            $fails.Add("${where}: (rows ...) needs a (kinds ...) clause - what each cell of the answer is")
        } elseif ($expectNode.Items.Count -ge 2 -and $expectNode.Items[1].Kind -eq 'list') {
            $kindsNode = $own['kinds'][0]
            $wide = $expectNode.Items[1].Items.Count
            $rowCount = $expectNode.Items.Count - 2
            $listCount = $kindsNode.Items.Count - 1
            $kindsRead = $true
            for ($ki = 1; $ki -lt $kindsNode.Items.Count; $ki++) {
                $kindList = $kindsNode.Items[$ki]
                if ($kindList.Kind -ne 'list') {
                    $fails.Add("${where}: (kinds ...) holds lists of kinds - one list for every row, or one a row (line $($kindList.Line))")
                    $kindsRead = $false
                    break
                }
                if ($kindList.Items.Count -ne $wide) {
                    $fails.Add("${where}: a list of $($kindList.Items.Count) kind(s) under a header $wide wide (line $($kindList.Line))")
                    $kindsRead = $false
                    break
                }
                $badKind = $false
                foreach ($kindNode in $kindList.Items) {
                    if ($kindNode.Kind -ne 'atom' -or $kindWords -cnotcontains ([string]$kindNode.Text).ToLowerInvariant()) { $badKind = $true; break }
                }
                if ($badKind) {
                    $fails.Add("${where}: a kind is one of $($kindWords -join ', ') (line $($kindList.Line))")
                    $kindsRead = $false
                    break
                }
            }
            if ($kindsRead) {
                if ($rowCount -eq 0) {
                    if ($listCount -ne 0) {
                        $fails.Add("${where}: (rows ...) holds its header alone, and (kinds ...) gives kinds for a row (line $($kindsNode.Line))")
                    }
                } elseif ($listCount -ne 1 -and $listCount -ne $rowCount) {
                    $fails.Add("${where}: $listCount list(s) of kinds for $rowCount row(s) - one list for every row, or one a row (line $($kindsNode.Line))")
                }
            }
        }
    } elseif ($own['kinds'].Count -gt 0) {
        $fails.Add("${where}: (kinds ...) goes with (rows ...) alone (line $($own['kinds'][0].Line))")
    }
    # (says ...) goes with (refuses ...), and with nothing else.
    if ($expectWord -ceq 'refuses') {
        if ($own['says'].Count -eq 0) {
            $fails.Add("${where}: (refuses ...) needs a (says ...) clause - the words the refusal shows")
        } else {
            $saysNode = $own['says'][0]
            if ($saysNode.Items.Count -ne 2 -or $saysNode.Items[1].Kind -ne 'str') {
                $fails.Add("${where}: (says ...) holds the refusal's words as one text (line $($saysNode.Line))")
            }
        }
    } elseif ($own['says'].Count -gt 0) {
        $fails.Add("${where}: (says ...) goes with (refuses ...) alone (line $($own['says'][0].Line))")
    }
}

# Rule 5, for (tables ...) (METAPROOF.4): each table is (name header row ...),
# written as a (rows ...) answer is, and held to what a live Table argument
# is. The runner (ProofTablesRead, VLA_Tests_Query.bas) refuses the same
# shapes, so a malformed table is caught here before a live run is spent.
function Test-ProofTables($tablesNode, [string]$where, $fails) {
    if ($tablesNode.Items.Count -lt 2) {
        $fails.Add("${where}: (tables ...) names no table (line $($tablesNode.Line))")
        return
    }
    $tableNames = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    for ($ti = 1; $ti -lt $tablesNode.Items.Count; $ti++) {
        $table = $tablesNode.Items[$ti]
        if ($table.Kind -ne 'list' -or $table.Items.Count -lt 2) {
            $fails.Add("${where}: a table is (name header row ...) - a name, then a header (line $($table.Line))")
            continue
        }
        $nameNode = $table.Items[0]
        if ($nameNode.Kind -ne 'atom') {
            $fails.Add("${where}: a table's name is a bare word (line $($nameNode.Line))")
            continue
        }
        $tname = $nameNode.Text
        if (-not $tableNames.Add($tname)) {
            $fails.Add("${where}: a second table named $tname - a Table's name is one name whatever its case (line $($nameNode.Line))")
        }
        $hdr = $table.Items[1]
        $wide = -1
        if ($hdr.Kind -eq 'list') {
            if ($hdr.Items.Count -eq 0) {
                $fails.Add("${where}: table $tname's header names no column (line $($hdr.Line))")
                continue
            }
            # Without case, as a keyed atom looks a column up (VLA_Identity.Fold).
            $cols = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
            $badHeader = ''
            foreach ($cn in $hdr.Items) {
                if ($cn.Kind -eq 'list') { $badHeader = 'a list where a column name belongs'; break }
                if ($cn.Text -eq '') { $badHeader = 'a column with no name'; break }
                if (-not $cols.Add($cn.Text)) { $badHeader = "two columns named $($cn.Text), whatever their case - a keyed atom could not tell them apart"; break }
            }
            if ($badHeader -ne '') {
                $fails.Add("${where}: table ${tname}: $badHeader (line $($hdr.Line))")
                continue
            }
            $wide = $hdr.Items.Count
        } elseif ($hdr.Kind -eq 'atom' -and $hdr.Text.ToLowerInvariant() -eq 'headless') {
            if ($table.Items.Count -lt 3) {
                $fails.Add("${where}: headless table $tname has no row, so nothing gives it a width (line $($table.Line))")
                continue
            }
        } else {
            $fails.Add("${where}: table $tname's header is a list of column names, or the word headless (line $($hdr.Line))")
            continue
        }
        for ($ri = 2; $ri -lt $table.Items.Count; $ri++) {
            $rowNode = $table.Items[$ri]
            if ($rowNode.Kind -ne 'list') {
                $fails.Add("${where}: every row of table $tname is a list of cells (line $($rowNode.Line))")
                break
            }
            if ($wide -lt 0) { $wide = $rowNode.Items.Count }
            if ($rowNode.Items.Count -eq 0) {
                $fails.Add("${where}: a row of table $tname holds no cell (line $($rowNode.Line))")
                break
            }
            if ($rowNode.Items.Count -ne $wide) {
                $fails.Add("${where}: a row $($rowNode.Items.Count) cells wide in table $tname, which is $wide wide (line $($rowNode.Line))")
                break
            }
            $listCell = $false
            foreach ($cellNode in $rowNode.Items) {
                if ($cellNode.Kind -eq 'list') { $listCell = $true; break }
            }
            if ($listCell) {
                $fails.Add("${where}: a list where a cell of table $tname belongs (line $($rowNode.Line))")
                break
            }
        }
    }
}

Write-Output '=== PROOF CORPUS (scripts/proofs, METAPROOF.1) ==='
Write-Output ("  message ids read from VLA_Messages.bas: {0}" -f $knownIds.Count)

# --- rule 8: the baseline, both ways --------------------------------------
$present = @()
if (Test-Path -LiteralPath $ProofsDir) {
    $present = @(Get-ChildItem -LiteralPath $ProofsDir -Filter '*.vla' -File | ForEach-Object { $_.Name } | Sort-Object)
}
foreach ($pf in $present) {
    if (-not $floors.Contains($pf)) {
        $failures.Add("scripts/proofs/$pf is not in this script's baseline - add it to `$floors, with the fewest proofs it may hold, in the commit that adds it")
    }
}
foreach ($pf in $floors.Keys) {
    if ($present -notcontains $pf) {
        $failures.Add("scripts/proofs/$pf is in the baseline but missing - the proofs it held are gone, and nothing else would say so")
    }
}

# The files that passed rules 1-8, for rule 9: the translation takes a
# proof's shape as given.
$clingoReady = New-Object System.Collections.Generic.List[object]

foreach ($pf in $present) {
    $label = "scripts/proofs/$pf"
    # rule 2: a file is its engine's, by its name.
    $fileEngine = [IO.Path]::GetFileNameWithoutExtension($pf).ToLowerInvariant()
    if ($proofEngines -cnotcontains $fileEngine) {
        $failures.Add("${label}: a proof file is named for its engine, one of: $($proofEngines -join ', ') - each runner reads its own file")
        Write-Output ("  FAIL  {0}: named for no engine" -f $label)
        continue
    }
    $src = [IO.File]::ReadAllText((Join-Path $ProofsDir $pf))
    try {
        $toks = Get-ProofTokens $src $label
        $forms = ConvertTo-ProofForms $toks $label
    } catch {
        $failures.Add($_.Exception.Message)
        Write-Output ("  FAIL  {0}: does not read" -f $label)
        continue
    }

    $names = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $before = $failures.Count
    $proofCount = 0
    foreach ($form in $forms) {
        $proofCount++
        $where = "$label line $($form.Line)"
        # rule 2
        $head = Get-ProofHeadWord $form
        if ($head -cne ('test-' + $fileEngine)) {
            $failures.Add("${where}: a top-level form of $pf must be (test-$fileEngine ...) - its runner holds the file to its own forms")
            continue
        }
        $engine = $fileEngine
        # rule 3
        if ($form.Items.Count -lt 2 -or $form.Items[1].Kind -ne 'str') {
            $failures.Add("${where}: a proof's name is a ""quoted string"", right after its head")
            continue
        }
        $proofTitle = $form.Items[1].Text
        if (-not $names.Add($proofTitle)) {
            $failures.Add("${where}: a second proof named ""$proofTitle""")
        }
        # rule 4
        $programs = 0
        $programNode = $null
        $expectNode = $null
        $expectCount = 0
        $tablesNode = $null
        $tablesCount = 0
        # rule 10: the clauses that are a PROLOG proof's alone, by name.
        $own = @{}
        foreach ($ownWord in $prologClauses) { $own[$ownWord] = New-Object System.Collections.Generic.List[object] }
        for ($ci = 2; $ci -lt $form.Items.Count; $ci++) {
            $clauseNode = $form.Items[$ci]
            $clauseWord = Get-ProofHeadWord $clauseNode
            if ($clauseWord -eq 'program') {
                $programs++
                $programNode = $clauseNode
            } elseif ($clauseWord -eq 'tables') {
                $tablesCount++
                $tablesNode = $clauseNode
            } elseif ($expectHeads -ccontains $clauseWord) {
                $expectCount++
                $expectNode = $clauseNode
            } elseif ($engine -ceq 'prolog' -and $prologClauses -ccontains $clauseWord) {
                $own[$clauseWord].Add($clauseNode)
            } else {
                $failures.Add("${where}: (${clauseWord} ...) is not a clause a proof has (line $($clauseNode.Line))")
            }
        }
        if ($programs -ne 1) { $failures.Add("${where}: a proof has exactly one (program ...) clause, this one has $programs") }
        # rules 4 and 5, for the tables (METAPROOF.4)
        if ($tablesCount -gt 1) {
            $failures.Add("${where}: a proof has at most one (tables ...) clause, which holds every table; this one has $tablesCount")
        } elseif ($null -ne $tablesNode) {
            Test-ProofTables $tablesNode $where $failures
        }
        # rule 10, whatever the expectation: the program, the work, and what
        # goes with which expectation when the proof states exactly one.
        if ($engine -ceq 'prolog') {
            $oneProgram = $null
            if ($programs -eq 1) { $oneProgram = $programNode }
            $oneExpect = $null
            if ($expectCount -eq 1) { $oneExpect = $expectNode }
            Test-PrologProof $oneProgram $oneExpect $own $prologKinds $where $failures
        }
        if ($expectCount -ne 1) {
            $failures.Add("${where}: a proof states exactly one expectation, this one states $expectCount")
            continue
        }
        # rules 5-7
        $expectWord = Get-ProofHeadWord $expectNode
        switch -CaseSensitive ($expectWord) {
            'rows' {
                if ($engine -ceq 'prolog' -and $expectNode.Items.Count -ge 2 -and $expectNode.Items[1].Kind -ne 'list') {
                    $failures.Add("${where}: a PROLOG answer always has its header row - (rows headless ...) is not PROLOG's")
                } else {
                    Test-ProofRows $expectNode $where $failures
                }
            }
            'rows-in-any-order' {
                if ($engine -ceq 'prolog') {
                    $failures.Add("${where}: (rows-in-any-order ...) is not PROLOG's - its rows come in one order, the solver's")
                } else {
                    Test-ProofRows $expectNode $where $failures
                }
            }
            'answer' {
                if ($expectNode.Items.Count -ne 2 -or $expectNode.Items[1].Kind -ne 'atom' -or
                    @('true', 'false') -cnotcontains $expectNode.Items[1].Text.ToLowerInvariant()) {
                    $failures.Add("${where}: (answer ...) is (answer true) or (answer false)")
                }
            }
            'refuses' {
                if ($expectNode.Items.Count -ne 2 -or $expectNode.Items[1].Kind -ne 'atom') {
                    $failures.Add("${where}: (refuses ...) names exactly one message id")
                } elseif (-not $knownIds.Contains($expectNode.Items[1].Text)) {
                    $failures.Add("${where}: (refuses $($expectNode.Items[1].Text)) names no message id VLA_Messages.bas registers")
                }
            }
        }
    }
    # rule 8
    if ($floors.Contains($pf) -and $proofCount -lt $floors[$pf]) {
        $failures.Add("${label}: $proofCount proof(s), below its floor of $($floors[$pf]) - were proofs lost?")
    }
    $bad = $failures.Count - $before
    if ($bad -eq 0) {
        Write-Output ("  ok    {0}: {1} proof(s), floor {2}" -f $label, $proofCount, $floors[$pf])
        $clingoReady.Add([pscustomobject]@{ File = $pf; Label = $label; Forms = $forms })
    } else {
        Write-Output ("  FAIL  {0}: {1} proof(s), {2} problem(s)" -f $label, $proofCount, $bad)
    }
}

# --- rule 9: the clingo export is current (METAPROOF.2) -------------------
foreach ($pf in $present) {
    if (-not $clingoFloors.Contains($pf)) {
        $failures.Add("scripts/proofs/$pf is not in this script's clingo baseline - add it to `$clingoFloors, with the fewest proofs its export may carry, in the commit that adds it")
    }
}
$wantFiles = [ordered]@{}
$exportsMade = 0
foreach ($cr in $clingoReady) {
    try {
        $ex = ConvertTo-ClingoExport $cr.Forms ([IO.Path]::GetFileNameWithoutExtension($cr.File)) $cr.Label
    } catch {
        $failures.Add("$($cr.Label): its clingo export cannot be made - $($_.Exception.Message)")
        continue
    }
    $exportsMade++
    foreach ($fl in $ex.Files) { $wantFiles[$fl.Name] = $fl.Text }
    $clingoFloor = 0
    if ($clingoFloors.Contains($cr.File)) { $clingoFloor = $clingoFloors[$cr.File] }
    $mark = 'ok  '
    if ($ex.Exported -lt $clingoFloor) {
        $failures.Add("$($cr.Label): its clingo export carries $($ex.Exported) proof(s), below its floor of $clingoFloor - is the translation declining proofs it used to take?")
        $mark = 'FAIL'
    }
    if (($ex.Exported + $ex.Refusals + $ex.Skipped.Count) -eq 0 -and $ex.Others -gt 0) {
        # A file of another engine's proofs alone (prolog.vla): one line.
        Write-Output ("  {0}  clingo: {1}: {2} proof(s) of another engine, none of them clingo's to check - it is an oracle for DATALOG only; floor {3}" -f $mark, $cr.Label, $ex.Others, $clingoFloor)
        continue
    }
    Write-Output ("  {0}  clingo: {1}: {2} proof(s) exported and {3} control(s), floor {4}; {5} refusal(s) not exported" -f $mark, $cr.Label, $ex.Exported, ($ex.Files.Count - $ex.Exported), $clingoFloor, $ex.Refusals)
    foreach ($s in $ex.Skipped) { Write-Output ("          not exported: ""{0}"" - {1}" -f $s.Proof, $s.Reason) }
    if ($ex.Others -gt 0) { Write-Output ("          not clingo's to check: {0} proof(s) of another engine - clingo is an oracle for DATALOG only" -f $ex.Others) }
}
# The files themselves, only once every proof file is translated - a file
# that failed an earlier rule would make every one of its exports look stale.
if ($present.Count -gt 0 -and $exportsMade -eq $present.Count) {
    $onDisk = @()
    if (Test-Path -LiteralPath $ClingoDir) {
        $onDisk = @(Get-ChildItem -LiteralPath $ClingoDir -Filter 'proof-*.lp' -File | Where-Object { $_.Extension -eq '.lp' } | ForEach-Object { $_.Name } | Sort-Object)
    }
    $before = $failures.Count
    foreach ($nm in $wantFiles.Keys) {
        $lpPath = Join-Path $ClingoDir $nm
        if (-not (Test-Path -LiteralPath $lpPath)) {
            $failures.Add("tools/clingo/$nm is missing - run tools\proofs_lp.ps1, then clingo on it")
            continue
        }
        $have = [IO.File]::ReadAllText($lpPath) -replace "`r`n", "`n"
        if ($have -cne $wantFiles[$nm]) {
            $failures.Add("tools/clingo/$nm no longer matches its proof - run tools\proofs_lp.ps1, then clingo on it")
        }
    }
    foreach ($nm in $onDisk) {
        if (-not $wantFiles.Contains($nm)) {
            $failures.Add("tools/clingo/$nm is made by no proof now - run tools\proofs_lp.ps1, which removes it")
        }
    }
    $outOfStep = $failures.Count - $before
    if ($outOfStep -eq 0) {
        Write-Output ("  ok    clingo: all {0} file(s) in tools/clingo match the corpus" -f $wantFiles.Count)
    } else {
        Write-Output ("  FAIL  clingo: {0} file(s) in tools/clingo out of step with the corpus" -f $outOfStep)
    }
}

Write-Output ''
if ($failures.Count -eq 0) {
    Write-Output '=== CHECK: clean - every proof reads, is well-formed, names only real refusals, and its clingo export is current ==='
    exit 0
}
foreach ($f in $failures) { Write-Output "FAIL: $f" }
Write-Output ''
Write-Output "=== CHECK: FAILED - $($failures.Count) problem(s) ==="
exit 1
