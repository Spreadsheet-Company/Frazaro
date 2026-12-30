<#
check_sec35_cell_callers.ps1 - SEC.35's mechanical pin.

SEC.35: Excel lets a formula in a cell of ANY open workbook call a public
Function of a standard module of a loaded add-in by its name, wherever the
function's arguments are values a cell can hand over. Such a workbook holds
no macro, so Excel's macro settings are not asked about it, and none of
Frazaro's gates is asked either: each stands where a program runs or writes
a formula, and here no program runs. Measured 2026-12-18 on the development
workbook: =VLA.xlsm!VlaReadFile("C:\Windows\win.ini"), typed into a cell of
a new workbook, showed that file's text.

The fix is a guard, VLA_Provenance.VlaClosedToCells, called as the FIRST
statement of every entry that is not for a cell; it refuses when Excel says
a cell is calling. A guard at each entry is only as good as the list of
entries, and a list kept by hand goes stale the day someone adds a public
Function. This script is that list, derived from the source every run.

WHAT A CELL CAN CALL, as this script reads it: a Function (or Property Get)
of a standard module that is not Private, each of whose REQUIRED parameters
is a value or an object a cell can hand over ($cellTypes below). An Optional
or ParamArray parameter never hinders, since a cell can leave it out. ByRef
does not hinder. A parameter that is a list of one type (bytes() As Byte), a
Collection, a workbook, a class of the project or a user-defined type does:
no formula is thought able to hand one over. That last sentence is a reading
of how Excel coerces arguments and is NOT measured here; the probes of the
owner's pass ask it (VLA_Tests_Host.VlaCellCallerProbes, the VlaWhoCalls
family), and so do two others this script takes on trust: that a formula
does not reach a Private Function of another workbook, and does not reach a
Sub.

WHAT IS CHECKED, rule 1 - every Function a cell can call, in a module that
ships, is exactly one of five things:
  a worksheet function   on $worksheetFunctions: SQL, DATALOG and their kin,
                         which are FOR cells;
  closed                 its first statement is the guard, naming it;
  silent                 on $silentToCells, and its first statement is
                             If VLA_Provenance.VlaACellIsCalling() Then Exit Function
                         so that it leaves with no answer when a cell asks.
                         For an entry that the code a worksheet function
                         runs may reach: the guard there would raise its
                         refusal inside that function (rule 2);
  quiet                  by the scan below: along its calls it reaches
                         nothing outside its arguments and keeps nothing;
  open by a reason       on $openByWord, with the reason it stays open.
A new public Function is none of the five until someone decides which, and
fails here until then. A name on a list that no longer needs to be there
fails too (a closed entry on a list, a listed function the scan finds quiet,
a name the source no longer has), so the lists cannot rot quietly.

THE SCAN (rule 1's "quiet"). A function's closure is itself and every
procedure whose name stands in a body of the closure: calls are followed BY
NAME, so the closure is over-counted and never under-counted for a call
written by name. A function is quiet when no body of its closure
  * matches a pattern of $reach: a file read or written, a workbook opened
    or saved, another program, the registry, the VBA project, a procedure
    run by a text, a dialog, any of Excel's own objects, the environment,
    another task given the processor, a form;
  * makes an object by CreateObject other than the three of $quietObjects,
    or by New other than a Collection or a class of the project;
  * names an API a module declares;
  * sets a member of, or calls a method as a statement on, an object it was
    handed (a parameter typed as one of Excel's objects, as Object or as
    Variant, or a local typed as one of Excel's);
  * declares a Static variable, or names a module-level variable, its own
    module's or another's public one, that a local of the same name does
    not hide - apart from $allowedState, each with its reason.
The clock (Now, Timer) is not reach: the engines profile by it. Reading a
cell it was handed is not reach either; that is what a worksheet function
does. A call through a text (Application.Run "name") is reach of its own
kind and is not followed.

WHAT IS CHECKED, rule 2 - no open function reaches a closed one. The guard
asks Excel who entered Visual Basic, and that is a cell for as long as a
worksheet function runs. So a worksheet function, a quiet function or one
open by a reason whose closure holds a closed entry would be refused on the
way to its own answer. This rule found its first case the day it was
written: PROLOG's recorder reads the catalogue's last refusal, which is why
those two readers are silent and not closed.

WHAT IS CHECKED, rule 3 - the guard has its shape: it asks
Application.Caller, raises the catalogue's sec35-closed-to-cells, holds no
error handler (if Excel cannot say who is calling, the entry does nothing),
and its rule compares the caller's type with "Range" exactly; the silent
form's question, VlaACellIsCalling, is that rule over Application.Caller
and nothing else. And a Function that calls the guard anywhere calls it
FIRST: after an On Error Resume Next its refusal would be swallowed.

WHAT IS CHECKED, rule 3b - a module that ships hands Excel no text to
evaluate (Evaluate, ExecuteExcel4Macro): a function closed to cells that
the text named would run with no cell calling (SEC.35, Found 8). The
command that solves an OPTIMIZE cell reads its arguments from their text.

WHAT IS CHECKED, rule 4 - Option Private Module stands in every module that
ships, except where a worksheet function lives (it must stay in Excel's
lists) and the modules of $notPrivate, each with its reason. By Microsoft's
note 199200 that statement only keeps a function out of Excel's lists, a
cell still calling it; it is belt beside the guard and closes nothing by
itself, which is why rule 1 does not read it.

WHAT IS CHECKED, rule 5 - the suite asks what this script lists. The host
suite's TestCellCallersHost types every closed entry into a cell, from the
list in VLA_Tests_Host.ClosedEntries; that list must hold exactly the closed
entries of the modules that ship, each under its module and with a letter
for each argument it must be given, and SilentEntries beside it exactly the
silent ones, which the test requires to show a cell nothing. The first
closed entry asked stands in a module
that says no Option Private Module, so that the test's precaution (the first
entries asked harm nothing, and the test stops at the first that answers)
holds even if that statement should hide a module's functions from cells.

THE DEVELOPMENT MODULES (every .bas of src\ that VLA_Build.bas does not
ship) are read the same way and REPORTED, not failed, unless -Strict: they
are in no add-in, and the development workbook is open only on a
developer's machine. A function there that a cell can call and that is
neither closed nor quiet is named in the report.

WHAT IS NOT CHECKED: anything Excel does. That the guard refuses a cell is
the host suite's test and the owner's pass. Whether Excel names a cell as
the caller where a formula is evaluated somewhere else (a name read by a
conditional format or a validation rule) is the probes'. And a button on a
sheet reaches any public procedure, a Sub as well, with a text as its
caller and its arguments written in the text: the guard does not see a
click, and this script holds no list against it (SEC.35's record, Found).
Two entries' shape matters there. The writers of Excel's auto-load list
take no path, whoever calls (VLA_IDE.VlaRegisterForAutoLoad and
VlaUnregisterAutoLoad, since SEC.33's build): each acts on the add-in's
own file alone, and its work stands in a Sub handed the registry as an
object. A Sub is on none of this script's lists, a formula not being
thought to reach one; tools\check_autoload_twin.ps1 holds that pair's
shape. The reader of a file keeps its shape for now, closed to cells and
no more: it takes any path (VLA_Loader.VlaReadFile). SEC.35's record says
why it waits.

NOT wired into VlaSelfTest, same reasoning the other tools\check_*.ps1 scans
give: a step a human runs, and CI's ratchets job.

Usage:  powershell -File tools\check_sec35_cell_callers.ps1 [-ShowAll] [-Strict]
        -SrcDir <folder>  reads another folder's modules (a broken copy,
                          to see this script fail)
        -Control          breaks a copy of src\ twelve ways, one at a
                          time, and requires each to fail by name
Exit code: 0 if every rule holds; 1 otherwise.
#>
param(
    [string]$SrcDir = '',
    [switch]$Strict,
    [switch]$ShowAll,
    [switch]$Control
)

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if (-not $SrcDir) { $SrcDir = Join-Path $repoRoot 'src' }

# ---------------------------------------------------------------------------
#  The lists, hand-maintained, each entry a decision someone made.
# ---------------------------------------------------------------------------

# Meant for cells.
$worksheetFunctions = @(
    'VLA_Sql.SQL'
    'VLA_Datalog.DATALOG'
    'VLA_Prolog.PROLOG'
    'VLA_Optimize.OPTIMIZE'
    'VLA_Optimize.OPTIMISE'
    'VLA_Optimize.OPTIMIZE_STATUS'
    'VLA_Optimize.OPTIMIZE_VIOLATIONS'
)

# Open to cells though the scan does not find them quiet, and why.
# 2026-12-18, SEC.35: twenty-seven. Four kinds: what a worksheet function
# itself runs; counts of the last grounding; the comparison's tables and its
# one entry called once a cell, each emptied or shut when a comparison ends
# (VLA_Diff.DiffRun); and the runtime's helpers above the inject boundary,
# which cannot ask the guard, since that text is copied into a person's
# workbook as written and has no VLA_Provenance beside it there.
$runtimeReason = "a helper of compiled programs, above the inject boundary: its text is copied into a person's workbook as written, where no guard stands beside it"
$openByWord = [ordered]@{
    'VLA.VlaReadForms'                  = "the reader, which the engines' worksheet functions call on their program's text"
    'VLA_Datalog.DatalogRun'            = "DATALOG's own run, which its worksheet function calls"
    'VLA_Prolog.PrologRun'              = "PROLOG's own run, which its worksheet function calls"
    'VLA_Optimize.OptimizeRun'          = "OPTIMIZE's own run, which its worksheet functions call"
    'VLA_Datalog.DatalogGroundRowsLaid' = 'a count of the last grounding, which OPTIMIZE reads at its own run'
    'VLA_Datalog.DatalogGroundPeakStep' = 'a count of the last grounding, which OPTIMIZE reads at its own run'
    'VLA_Datalog.DatalogGroundOverflow' = "the last grounding's overflow, which OPTIMIZE reads at its own run"
    'VLA_Align.AlignIdOfText'           = "a comparison's table, asked once a cell; VLA_Diff.DiffRun empties it as it ends"
    'VLA_Align.AlignIdOfNumber'         = "a comparison's table, asked once a cell; VLA_Diff.DiffRun empties it as it ends"
    'VLA_Align.AlignIsStill'            = "a comparison's table; VLA_Diff.DiffRun empties it as it ends"
    'VLA_Align.AlignNewOf'              = "a comparison's table, asked once a cell; VLA_Diff.DiffRun empties it as it ends"
    'VLA_Diff.DiffCell'                 = 'called once a cell by a reader; it keeps nothing unless DiffSheet, which is closed, opened a sheet, and DiffRun shuts the store'
    'VLA_Runtime.VlaCapturedMessages'   = $runtimeReason
    'VLA_Runtime.VlaStopReport'         = $runtimeReason
    'VLA_Runtime.VlaControlReport'      = $runtimeReason
    'VLA_Runtime.VlaTraceOn'            = $runtimeReason
    'VLA_Runtime.VlaReadRunProvenance'  = $runtimeReason
    'VLA_Runtime.VlaTraceReport'        = $runtimeReason
    'VLA_Runtime.VlaCount'              = $runtimeReason
    'VLA_Runtime.VlaFindRow'            = $runtimeReason
    'VLA_Runtime.VlaSheetExists'        = $runtimeReason
    'VLA_Runtime.VlaSheetCount'         = $runtimeReason
    'VLA_Runtime.VlaCopySheet'          = $runtimeReason
    'VLA_Runtime.VlaFilterField'        = $runtimeReason
    'VLA_Runtime.VlaJoinRange'          = $runtimeReason
    'VLA_Runtime.VlaFindText'           = $runtimeReason
    'VLA_Runtime.VlaCountText'          = $runtimeReason
    'VLA_Runtime.VlaPutValue'           = $runtimeReason
    'VLA_Provenance.VlaACellIsCalling'  = "the silent form's question: it answers only whether a cell is calling, which a cell knows"
}

# Silent: each leaves with no answer when a cell asks, and why it is not
# closed instead.
# 2026-12-18, SEC.35: two, the catalogue's readers of the last refusal. A
# refusal's words can quote what a person typed, so no cell may read them;
# and PROLOG's recorder (VLA_Prolog.PrologRunRecorded) reads them inside a
# run a worksheet function began, where the guard's refusal would replace
# the run's own and leave the recorder unset.
$silentToCells = [ordered]@{
    'VLA_Messages.VlaLastRaisedMsgId'   = "the last refusal's id, which PROLOG's recorder reads inside a run a worksheet function began"
    'VLA_Messages.VlaLastRaisedMsgText' = "the last refusal's words, which PROLOG's recorder reads inside a run a worksheet function began"
}

# In a development module, open on purpose.
$probes = [ordered]@{
    'VLA_Tests_Host.VlaWhoCalls' = "a probe of the owner's pass, meant for a cell: it answers with what Excel says of its caller"
}

# Shipped modules that do not say Option Private Module, beside the ones a
# worksheet function lives in.
$notPrivate = [ordered]@{
    'VLA_Runtime' = "its head, the Option lines among it, is copied into a person's workbook as written"
    'VLA_IDE'     = 'the ribbon, the menu, a key and a timer run its procedures by their names; what the statement does to a name asked for from outside the project is not measured'
    'VLA_Events'  = 'a button on a sheet runs its dispatcher by name from outside the project, as above'
}

# Module-level state a quiet function may name, and in which procedures.
# '*' is any procedure of the variable's module.
$allowedState = [ordered]@{
    'VLA_Messages.mlastraisedid'   = @('RaiseMsg')   # every refusal writes it; its two readers are closed
    'VLA_Messages.mlastraisedtext' = @('RaiseMsg')
    'VLA_Digest.mh'                = @('*')          # SHA-256's tables: the same whoever asks
    'VLA_Digest.mk'                = @('*')
    'VLA_Digest.mready'            = @('*')
}

# What a cell can hand to a parameter.
$cellTypes = @('string', 'long', 'integer', 'double', 'boolean', 'variant', 'single', 'currency', 'date',
               'byte', 'longlong', 'longptr', 'object', 'range', 'excel.range', 'decimal')
$numberTypes = @('long', 'integer', 'byte', 'longlong', 'longptr', 'double', 'single', 'currency', 'date', 'decimal')
$objectTypes = @('object', 'range', 'excel.range')

# Objects CreateObject may make in a quiet function.
$quietObjects = @('scripting.dictionary', 'vbscript.regexp', 'system.collections.arraylist')

# Reach, a kind and its pattern, read over a body with comments and texts
# taken out.
$reach = [ordered]@{
    'a file written'      = '\bOpen\b[^\n]*\bFor\s+(Output|Append|Binary|Random)\b|\bSaveToFile\b|\bKill\b|\bMkDir\b|\bRmDir\b|\bFileCopy\b|^\s*Name\s+\S+\s+As\b|\bPrint\s+#|\bPut\s+#|\bWrite\s+#|\bSetAttr\b'
    'a file read'         = '\bOpen\b[^\n]*\bFor\s+(Input|Binary)\b|\bLoadFromFile\b|\bDir\$?\s*\(|\bFileLen\b|\bFileDateTime\b|\bGetAttr\b|\bOpenTextFile\b|\bLine\s+Input\b|\bGet\s+#|\bFreeFile\b|\bCurDir\b|\bChDir\b|\bChDrive\b'
    'a workbook opened or saved' = '\.SaveAs\b|\.SaveCopyAs\b|\bWorkbooks\s*\.\s*(Open|Add)\b|\.Save\b(?!d)'
    'another program'     = '\bShell\s*\(|\bGetObject\s*\(|\bShellExecute\b|\bSendKeys\b'
    'the registry'        = '\.RegWrite\b|\.RegDelete\b|\.RegRead\b|\bSaveSetting\b|\bGetSetting\b|\bDeleteSetting\b|\bGetAllSettings\b'
    'the VBA project'     = '\bVBProject\b|\bVBComponents\b|\bCodeModule\b|\bVBE\b'
    'a procedure run by a text' = '\bApplication\s*\.\s*Run\b|\bCallByName\b|\.OnTime\b|\.OnKey\b|\bExecuteExcel4Macro\b|\.OnAction\b|\bEvaluate\s*\('
    'a dialog'            = '\bMsgBox\b|\bInputBox\b|\.Show\b|\bGetOpenFilename\b|\bGetSaveAsFilename\b|\bFileDialog\b'
    "Excel's own objects" = '\bApplication\b|\bThisWorkbook\b|\bActiveWorkbook\b|\bActiveSheet\b|\bActiveCell\b|\bSelection\b|\bWorkbooks\b|\bWorksheets\b|\bSheets\b|\bActiveWindow\b|\bCommandBars\b'
    'the environment'     = '\bEnviron\$?\s*\('
    'the processor given away' = '\bDoEvents\b|\bAppActivate\b'
    'a form'              = '\bfrmCLI\b|\bUserForms\b|\bLoad\s+\w+|\bUnload\s+\w+'
}

$sheetTypes      = @('range', 'worksheet', 'workbook', 'listobject', 'shape', 'chart', 'name', 'window', 'object', 'variant',
                     'excel.range', 'excel.worksheet', 'excel.workbook')
$localSheetTypes = @($sheetTypes | Where-Object { $_ -ne 'object' -and $_ -ne 'variant' })

# ---------------------------------------------------------------------------
#  -Control: this script's own proof. A copy of src\ broken twelve ways.
# ---------------------------------------------------------------------------
if ($Control) {
    $self = $MyInvocation.MyCommand.Path
    $shell = (Get-Process -Id $PID).Path
    $work = Join-Path ([IO.Path]::GetTempPath()) ("frazaro_sec35_control_" + $PID)
    $latin = [Text.Encoding]::GetEncoding(28591)
    $cases = @(
        @{ Name = 'a guard taken out'; File = 'VLA_Loader.bas'
           Old = "    VLA_Provenance.VlaClosedToCells ""VlaReadFile""`r`n"; New = ''
           Want = 'VLA_Loader.VlaReadFile is none of the five' }
        @{ Name = 'a guard that is not the first statement'; File = 'VLA_Loader.bas'
           Old = "    VLA_Provenance.VlaClosedToCells ""VlaReadFile""`r`n"
           New = "    On Error Resume Next`r`n    VLA_Provenance.VlaClosedToCells ""VlaReadFile""`r`n"
           Want = 'VLA_Loader.VlaReadFile calls the guard, and not as its first statement' }
        @{ Name = 'a guard that names another entry'; File = 'VLA_Loader.bas'
           Old = '    VLA_Provenance.VlaClosedToCells "VlaReadFile"'; New = '    VLA_Provenance.VlaClosedToCells "VlaReadFiles"'
           Want = 'VLA_Loader.VlaReadFile begins with the guard, which names VlaReadFiles' }
        @{ Name = 'a new public Function that reads a file'; File = 'VLA_Identity.bas'; Append = $true
           New = "`r`nPublic Function FoldFile(ByVal p As String) As String`r`n    FoldFile = CStr(FileLen(p))`r`nEnd Function`r`n"
           Want = 'VLA_Identity.FoldFile is none of the five' }
        @{ Name = 'a quiet function that keeps something'; File = 'VLA_Identity.bas'; Append = $true
           New = "`r`nPublic Function FoldCount(ByVal s As String) As Long`r`n    Static seen As Long`r`n    seen = seen + Len(s)`r`n    FoldCount = seen`r`nEnd Function`r`n"
           Want = 'VLA_Identity.FoldCount is none of the five' }
        @{ Name = 'a new public Function that reads what the guard keeps'; File = 'VLA_Identity.bas'; Append = $true
           New = "`r`nPublic Function FoldRefusals(ByVal s As String) As Long`r`n    FoldRefusals = VLA_Provenance.VlaCellRefusals() + Len(s)`r`nEnd Function`r`n"
           Want = 'VLA_Identity.FoldRefusals is none of the five' }
        @{ Name = 'an open function that reaches a closed one'; File = 'VLA_Datalog.bas'
           Old = "    If mOverKind = 0 Then Exit Function`r`n"
           New = "    If mOverKind = 0 Then Exit Function`r`n    If mOverKind < 0 Then Debug.Print VLA_Lint.VlaLintFormat("""")`r`n"
           Want = 'VLA_Datalog.DatalogGroundOverflow is open to cells and reaches a closed entry: VLA_Lint.VlaLintFormat is closed to cells' }
        @{ Name = 'a silent reader that answers a cell'; File = 'VLA_Messages.bas'
           Old = "Public Function VlaLastRaisedMsgId() As String`r`n    If VLA_Provenance.VlaACellIsCalling() Then Exit Function`r`n"
           New = "Public Function VlaLastRaisedMsgId() As String`r`n"
           Want = 'VLA_Messages.VlaLastRaisedMsgId is on $silentToCells and does not begin with the silent form' }
        @{ Name = 'the statement taken out of a module'; File = 'VLA_Loader.bas'
           Old = "Option Explicit`r`nOption Private Module`r`n"; New = "Option Explicit`r`n"
           Want = 'VLA_Loader does not say Option Private Module' }
        @{ Name = "an entry the suite's list lacks"; File = 'VLA_Tests_Host.bas'
           Old = ' VlaReadFile:S'; New = ''
           Want = "VLA_Loader.VlaReadFile is closed and the suite's list does not ask it" }
        @{ Name = "an error handler in the guard"; File = 'VLA_Provenance.bas'
           Old = "    If Not VlaCallerIsACell(TypeName(Application.Caller)) Then Exit Sub`r`n"
           New = "    On Error Resume Next`r`n    If Not VlaCallerIsACell(TypeName(Application.Caller)) Then Exit Sub`r`n"
           Want = 'the guard holds an error handler' }
        @{ Name = 'a text handed Excel to evaluate'; File = 'VLA_Identity.bas'; Append = $true
           New = "`r`nPublic Sub FoldEvaluated(ByVal s As String)`r`n    Debug.Print Application.Evaluate(s)`r`nEnd Sub`r`n"
           Want = 'VLA_Identity.FoldEvaluated hands Excel a text to evaluate' }
    )
    $bad = New-Object System.Collections.Generic.List[string]
    Write-Output '=== SEC.35 CELL CALLERS: the control ==='
    try {
        $clean = & $shell -NoProfile -ExecutionPolicy Bypass -File $self -SrcDir $SrcDir
        if ($LASTEXITCODE -ne 0) { $bad.Add('the source as it stands does not pass, so nothing below proves anything') }
        else { Write-Output '  control: the source as it stands passes' }
        foreach ($c in $cases) {
            if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
            [void](New-Item -ItemType Directory -Path $work)
            Copy-Item -Path (Join-Path $SrcDir '*') -Destination $work -Recurse
            $path = Join-Path $work $c.File
            $text = [IO.File]::ReadAllText($path, $latin)
            $text = $text -replace "`r`n", "`n" -replace "`n", "`r`n"
            if ($c.Append) {
                $text = $text + $c.New
            } else {
                $at = $text.IndexOf($c.Old)
                if ($at -lt 0 -or $text.IndexOf($c.Old, $at + 1) -ge 0) {
                    $bad.Add("$($c.Name): its anchor does not stand exactly once in $($c.File)")
                    continue
                }
                $text = $text.Substring(0, $at) + $c.New + $text.Substring($at + $c.Old.Length)
            }
            [IO.File]::WriteAllText($path, $text, $latin)
            $out = & $shell -NoProfile -ExecutionPolicy Bypass -File $self -SrcDir $work
            $code = $LASTEXITCODE
            $said = @($out | Where-Object { $_ -like "*$($c.Want)*" })
            if ($code -ne 1 -or $said.Count -eq 0) {
                $bad.Add("$($c.Name): wanted exit 1 and a line holding '$($c.Want)', got exit $code")
            } else {
                Write-Output "  control: $($c.Name) fails by name"
            }
        }
    } finally {
        if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
    }
    if ($bad.Count -gt 0) {
        foreach ($b in $bad) { Write-Output "  FAIL: $b" }
        Write-Output "FAIL: check_sec35_cell_callers -Control: $($bad.Count) of its cases did not go as they should"
        exit 1
    }
    Write-Output "OK: check_sec35_cell_callers -Control: the source passes, and each of $($cases.Count) breaks fails by name"
    exit 0
}

# ---------------------------------------------------------------------------
#  The reader: a module as its module-level names and its procedures.
# ---------------------------------------------------------------------------
$latin1   = [Text.Encoding]::GetEncoding(28591)
$ci       = [Text.RegularExpressions.RegexOptions]::IgnoreCase
$ciMulti  = [Text.RegularExpressions.RegexOptions]'IgnoreCase, Multiline'
$cmp      = [StringComparer]::OrdinalIgnoreCase

$rxString  = New-Object regex '"(?:[^"]|"")*"'
$rxCont    = New-Object regex '(^|\s)_\s*$'
$rxHead    = New-Object regex '^\s*(?:(Public|Private|Friend)\s+)?(?:(Static)\s+)?(Sub|Function|Property\s+Get|Property\s+Let|Property\s+Set)\s+(\w+)\s*(.*)$', $ci
$rxEnd     = New-Object regex '^\s*End\s+(Sub|Function|Property)\b', $ci
$rxDeclare = New-Object regex '^\s*(?:(?:Public|Private)\s+)?Declare\s+(?:PtrSafe\s+)?(?:Sub|Function)\s+(\w+)', $ci
$rxParam   = New-Object regex '^(?:(Optional)\s+)?(?:(ByVal|ByRef)\s+)?(?:(ParamArray)\s+)?(\w+)(\s*\(\s*\))?(?:\s+As\s+([\w.]+))?(?:\s*=\s*(.*))?$', $ci
$rxLevel   = New-Object regex '^(Public|Private|Dim|Global)\s+(Const\s+)?(.*)$', $ci
$rxDim     = New-Object regex '^\s*(Dim|Static|Const)\s+(.*)$', $ci
$rxHasDim  = New-Object regex '\b(Dim|Static|Const)\s', $ci
$rxDimName = New-Object regex '^\s*(?:WithEvents\s+)?(\w+)(?:\s*\([^)]*\))?(?:\s+As\s+(?:New\s+)?([\w.]+))?', $ci
$rxGuard   = New-Object regex '^\s*(?:VLA_Provenance\s*\.\s*)?VlaClosedToCells\b'
$rxGuardOf = New-Object regex '^\s*(?:VLA_Provenance\.)?VlaClosedToCells\s+"(\w+)"\s*$'
$rxSilent  = New-Object regex '^\s*If\s+(?:VLA_Provenance\.)?VlaACellIsCalling\(\)\s+Then\s+Exit\s+Function\s*$'
$rxCodeWithTexts = New-Object regex '^(?:[^"'']|"(?:[^"]|"")*")*'

$failures = New-Object System.Collections.Generic.List[string]
function Add-Failure([string]$text) { $script:failures.Add($text) }

# Commas outside parentheses part a list.
function Split-Top([string]$text) {
    $out = New-Object System.Collections.Generic.List[string]
    $depth = 0
    $from = 0
    for ($k = 0; $k -lt $text.Length; $k++) {
        $ch = $text[$k]
        if ($ch -eq '(') { $depth++ }
        elseif ($ch -eq ')') { $depth-- }
        elseif ($ch -eq ',' -and $depth -eq 0) {
            $out.Add($text.Substring($from, $k - $from))
            $from = $k + 1
        }
    }
    if ($from -lt $text.Length) { $out.Add($text.Substring($from)) }
    return ,$out
}

# A head's parameters from its opening parenthesis; what follows the closing
# one comes back in $after.
function Read-Params([string]$text, [ref]$after, [string]$where) {
    $params = New-Object System.Collections.ArrayList
    $depth = 0
    $from = 1
    $end = -1
    $parts = New-Object System.Collections.Generic.List[string]
    for ($k = 0; $k -lt $text.Length; $k++) {
        $ch = $text[$k]
        if ($ch -eq '(') { $depth++ }
        elseif ($ch -eq ')') {
            $depth--
            if ($depth -eq 0) { $end = $k; break }
        }
        elseif ($ch -eq ',' -and $depth -eq 1) {
            $parts.Add($text.Substring($from, $k - $from))
            $from = $k + 1
        }
    }
    if ($end -lt 0) { throw "${where}: a head whose parameters do not close" }
    $last = $text.Substring($from, $end - $from)
    if ($last.Trim().Length -gt 0) { $parts.Add($last) }
    $after.Value = $text.Substring($end + 1)
    foreach ($part in $parts) {
        $m = $rxParam.Match($part.Trim())
        if (-not $m.Success) { throw "${where}: a parameter this script does not read: $part" }
        $type = 'Variant'
        if ($m.Groups[6].Success) { $type = $m.Groups[6].Value }
        [void]$params.Add([pscustomobject]@{
            Name       = $m.Groups[4].Value
            Optional   = $m.Groups[1].Success
            ParamArray = $m.Groups[3].Success
            IsArray    = $m.Groups[5].Success
            Type       = $type
        })
    }
    return ,$params
}

function Read-VbaModule([string]$path, [bool]$standard) {
    $name = [IO.Path]::GetFileNameWithoutExtension($path)
    $raw  = [IO.File]::ReadAllText($path, $latin1) -replace "`r`n", "`n" -replace "`r", "`n" -split "`n"
    $mod = [pscustomobject]@{
        Name = $name; File = [IO.Path]::GetFileName($path); Standard = $standard
        Procs = New-Object System.Collections.ArrayList
        Level = @{}; PublicLevel = @{}; PrivateLevel = @{}
        PrivateModule = $false
        Declares = New-Object System.Collections.Generic.List[string]
    }
    $cur = $null
    $inType = $false
    $i = 0
    while ($i -lt $raw.Length) {
        $start = $i
        $line = $raw[$i]
        while ($rxCont.IsMatch($line) -and ($i + 1) -lt $raw.Length) {
            $line = ($line -replace '_\s*$', '') + $raw[$i + 1]
            $i++
        }
        $i++
        $code = $rxString.Replace($line, '""')
        $q = $code.IndexOf("'")
        if ($q -ge 0) { $code = $code.Substring(0, $q) }
        if ($code -match '^\s*Rem(\s|$)') { $code = '' }
        $s = $code.Trim()

        if ($null -ne $cur) {
            if ($rxEnd.IsMatch($s)) {
                [void]$mod.Procs.Add($cur)
                $cur = $null
                continue
            }
            [void]$cur.Code.Add($code)
            [void]$cur.Raw.Add($line)
            [void]$cur.Nums.Add($start + 1)
            continue
        }

        if ($s.Length -eq 0) { continue }
        if ($s -match '^(End\s+)?(Type|Enum)\b' -or $s -match '^(Public|Private)\s+(Type|Enum)\b') {
            $inType = -not ($s -match '^End\s+')
            continue
        }
        if ($inType) { continue }
        if ($s -match '^Option\s') {
            if ($s -match '^Option\s+Private\s+Module\b') { $mod.PrivateModule = $true }
            continue
        }
        if ($s -match '^Attribute\s' -or $s.StartsWith('#')) { continue }
        $d = $rxDeclare.Match($s)
        if ($d.Success) { $mod.Declares.Add($d.Groups[1].Value); continue }
        $h = $rxHead.Match($s)
        if ($h.Success) {
            $vis = 'Public'
            if ($h.Groups[1].Success) { $vis = $h.Groups[1].Value.Substring(0, 1).ToUpper() + $h.Groups[1].Value.Substring(1).ToLower() }
            $kind = ($h.Groups[3].Value -replace '\s+', ' ')
            $kind = (($kind -split ' ') | ForEach-Object { $_.Substring(0, 1).ToUpper() + $_.Substring(1).ToLower() }) -join ' '
            $rest = $h.Groups[5].Value.Trim()
            $params = New-Object System.Collections.ArrayList
            if ($rest.StartsWith('(')) {
                $after = ''
                $params = Read-Params $rest ([ref]$after) "$($mod.File):$($start + 1)"
            }
            $cur = [pscustomobject]@{
                Module = $name; Name = $h.Groups[4].Value; Lower = $h.Groups[4].Value.ToLower()
                Key = ($name + '.' + $h.Groups[4].Value.ToLower())
                Vis = $vis; Kind = $kind; Static = $h.Groups[2].Success
                Params = $params; Line = $start + 1; Standard = $standard
                Code = New-Object System.Collections.ArrayList
                Raw  = New-Object System.Collections.ArrayList
                Nums = New-Object System.Collections.ArrayList
            }
            continue
        }
        $m = $rxLevel.Match($s)
        if ($m.Success) {
            if ($m.Groups[2].Success) { continue }
            $rest = $m.Groups[3].Value -replace '^WithEvents\s+', ''
            $isPublic = ($m.Groups[1].Value -match '^(Public|Global)$')
            foreach ($part in (Split-Top $rest)) {
                $v = [regex]::Match($part.Trim(), '^(\w+)')
                if ($v.Success) {
                    $low = $v.Groups[1].Value.ToLower()
                    $mod.Level[$low] = $start + 1
                    if ($isPublic) { $mod.PublicLevel[$low] = $true } else { $mod.PrivateLevel[$low] = $true }
                }
            }
            continue
        }
    }
    if ($null -ne $cur) { throw "$($mod.File): the procedure $($cur.Name) does not end" }
    return $mod
}

# ---------------------------------------------------------------------------
#  What ships, and every module read.
# ---------------------------------------------------------------------------
$buildFile = Join-Path $SrcDir 'VLA_Build.bas'
$buildText = [IO.File]::ReadAllText($buildFile)
$modsMatch = [regex]::Match($buildText, 'mods\s*=\s*Array\(([^)]*)\)')
if (-not $modsMatch.Success) {
    Write-Error "No 'mods = Array(...)' line found in $buildFile - VLA_Build.bas's shipped-module list shape may have changed; update this script."
}
$shipNames = @([regex]::Matches($modsMatch.Groups[1].Value, '"([^"]*)"') | ForEach-Object { $_.Groups[1].Value })
if ($shipNames.Count -eq 0) { Write-Error "Parsed zero module names out of the mods array in $buildFile." }

$modules = @{}
foreach ($file in (Get-ChildItem -LiteralPath $SrcDir -File | Sort-Object Name)) {
    if ($file.Extension -notin @('.bas', '.cls', '.frm')) { continue }
    $modules[$file.BaseName] = Read-VbaModule $file.FullName ($file.Extension -eq '.bas')
}
foreach ($n in $shipNames) {
    if (-not $modules.ContainsKey($n)) { Write-Error "Shipped module '$n' (from VLA_Build.bas's mods array) has no .bas/.cls/.frm file in $SrcDir." }
}
$shipSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$shipNames)
$shipStandard = @($shipNames | Where-Object { $modules[$_].Standard })
$devStandard  = @($modules.Keys | Where-Object { $modules[$_].Standard -and -not $shipSet.Contains($_) } | Sort-Object)

# Every procedure by key and by name; every public module-level variable.
$procs = @{}
$byName = @{}
$publicVars = @{}
$declares = [System.Collections.Generic.HashSet[string]]::new($cmp)
foreach ($mod in $modules.Values) {
    foreach ($p in $mod.Procs) {
        $procs[$p.Key] = $p
        if (-not $byName.ContainsKey($p.Lower)) { $byName[$p.Lower] = New-Object System.Collections.ArrayList }
        [void]$byName[$p.Lower].Add($p)
    }
    if ($mod.Standard) {
        foreach ($v in $mod.PublicLevel.Keys) { $publicVars[$v] = $mod.Name }
        foreach ($d in $mod.Declares) { [void]$declares.Add($d) }
    }
}
$procNameSet = [System.Collections.Generic.HashSet[string]]::new([string[]]@($byName.Keys), $cmp)

$reachRx = [ordered]@{}
foreach ($k in $reach.Keys) { $reachRx[$k] = New-Object regex $reach[$k], $ciMulti }
$rxNew     = New-Object regex '\bNew\s+(?!Collection\b|VlaFrame\b|VlaSlice\b)([\w.]+)', $ci
$rxMakes   = New-Object regex '\bCreateObject\s*\(\s*"([^"]*)"', $ci
$rxMakesBy = New-Object regex '\bCreateObject\s*\(\s*[^"\s]', $ci
$rxIfThen  = New-Object regex '^\s*(?:If\b.*?\bThen\s+|Else\s+|ElseIf\b.*?\bThen\s+)(.*)$', $ci
$rxSetMember  = New-Object regex '^\s*(?:Set\s+|Let\s+)?([A-Za-z_]\w*)\s*(\([^=]*?\))?\s*\.\s*[\w.()\s,"]*?=(?!=)', $ci
$rxCallMember = New-Object regex '^\s*(?:Call\s+)?([A-Za-z_]\w*)\s*(\([^=]*?\))?\s*\.\s*(\w+)', $ci

# ---------------------------------------------------------------------------
#  One procedure's own facts: what its body reaches or keeps (the first
#  thing found, in words, or nothing), and the procedures it names.
# ---------------------------------------------------------------------------
$facts = @{}
function Get-Facts($p) {
    if ($script:facts.ContainsKey($p.Key)) { return $script:facts[$p.Key] }
    $mod = $script:modules[$p.Module]
    $text = [string]::Join("`n", [string[]]@($p.Code))
    $words = [System.Collections.Generic.HashSet[string]]::new([string[]][regex]::Split($text, '\W+'), $script:cmp)
    $why = $null

    # The names the procedure declares for itself, and the objects it holds.
    $locals = [System.Collections.Generic.HashSet[string]]::new($script:cmp)
    $handed = [System.Collections.Generic.HashSet[string]]::new($script:cmp)
    [void]$locals.Add($p.Lower)
    foreach ($q in $p.Params) {
        [void]$locals.Add($q.Name)
        if (-not $q.IsArray -and ($script:sheetTypes -contains $q.Type.ToLower())) { [void]$handed.Add($q.Name) }
    }
    foreach ($line in $p.Code) {
        if (-not $script:rxHasDim.IsMatch($line)) { continue }
        foreach ($stmt in $line.Split(':')) {
            $m = $script:rxDim.Match($stmt)
            if (-not $m.Success) { continue }
            foreach ($part in (Split-Top $m.Groups[2].Value)) {
                $v = $script:rxDimName.Match($part)
                if (-not $v.Success) { continue }
                [void]$locals.Add($v.Groups[1].Value)
                if ($m.Groups[1].Value -match '^Static$') {
                    if (-not $why) { $why = "keeps a Static variable, $($v.Groups[1].Value)" }
                } elseif ($v.Groups[2].Success -and ($script:localSheetTypes -contains $v.Groups[2].Value.ToLower())) {
                    [void]$handed.Add($v.Groups[1].Value)
                }
            }
        }
    }

    if (-not $why) {
        foreach ($k in $script:reachRx.Keys) {
            $m = $script:reachRx[$k].Match($text)
            if ($m.Success) { $why = "reaches $k ($($m.Value.Trim()))"; break }
        }
    }
    if (-not $why -and $text.IndexOf('CreateObject', [StringComparison]::OrdinalIgnoreCase) -ge 0) {
        for ($j = 0; $j -lt $p.Code.Count -and -not $why; $j++) {
            if ($p.Code[$j].IndexOf('CreateObject', [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
            $kept = $script:rxCodeWithTexts.Match($p.Raw[$j]).Value
            foreach ($m in $script:rxMakes.Matches($kept)) {
                if ($script:quietObjects -notcontains $m.Groups[1].Value.ToLower()) { $why = "makes a $($m.Groups[1].Value)"; break }
            }
            if (-not $why -and $script:rxMakesBy.IsMatch($kept)) { $why = 'makes an object named by a variable' }
        }
    }
    if (-not $why) {
        $m = $script:rxNew.Match($text)
        if ($m.Success) { $why = "makes a $($m.Groups[1].Value)" }
    }
    if (-not $why -and $script:declares.Count -gt 0) {
        foreach ($d in $script:declares) { if ($words.Contains($d)) { $why = "calls the API $d"; break } }
    }
    if (-not $why -and $handed.Count -gt 0) {
        foreach ($line in $p.Code) {
            if ($why) { break }
            if ($line.IndexOf('.') -lt 0) { continue }
            foreach ($part in [regex]::Split($line, ':(?!=)')) {
                if ($why) { break }
                $pieces = @($part)
                $m = $script:rxIfThen.Match($part)
                if ($m.Success) { $pieces = [regex]::Split($m.Groups[1].Value, '\bElse\s+', $script:ci) }
                foreach ($s in $pieces) {
                    $a = $script:rxSetMember.Match($s)
                    if ($a.Success -and $handed.Contains($a.Groups[1].Value)) { $why = "changes an object it was handed ($($s.Trim()))"; break }
                    $c = $script:rxCallMember.Match($s)
                    if ($c.Success -and $handed.Contains($c.Groups[1].Value) -and $s.IndexOf('=') -lt 0) { $why = "acts on an object it was handed ($($s.Trim()))"; break }
                }
            }
        }
    }
    # Module-level state: the module's own names and other modules' public
    # ones, where no local hides them. A class's variables are an object's.
    if (-not $why -and $mod.Standard) {
        foreach ($w in $words) {
            if ($locals.Contains($w)) { continue }
            $low = $w.ToLower()
            $owner = $null
            if ($mod.Level.ContainsKey($low)) { $owner = $mod.Name }
            elseif ($script:publicVars.ContainsKey($low)) { $owner = $script:publicVars[$low] }
            if (-not $owner) { continue }
            $full = "$owner.$low"
            if ($script:allowedState.Contains($full)) {
                $where = $script:allowedState[$full]
                if ($owner -eq $p.Module -and (($where -contains '*') -or ($where -contains $p.Name))) { continue }
            }
            $why = "names the module-level variable $owner.$w"
            break
        }
    }

    # The procedures it names: its own module's first, else every one of
    # that name that is not Private.
    $calls = New-Object System.Collections.ArrayList
    $named = [System.Collections.Generic.HashSet[string]]::new($words, $script:cmp)
    $named.IntersectWith($script:procNameSet)
    foreach ($w in $named) {
        $low = $w.ToLower()
        if ($low -eq $p.Lower -or $locals.Contains($w)) { continue }
        $own = "$($p.Module).$low"
        if ($script:procs.ContainsKey($own)) { [void]$calls.Add($own); continue }
        foreach ($t in $script:byName[$low]) { if ($t.Vis -ne 'Private') { [void]$calls.Add($t.Key) } }
    }
    $f = [pscustomobject]@{ Why = $why; Calls = $calls }
    $script:facts[$p.Key] = $f
    return $f
}

# The closure of a procedure, walked until $stop says so. $stop is given a
# key and that procedure's facts and answers a text (why the walk ends) or
# nothing. What comes back: that text with the way to it, or nothing.
function Find-InClosure($p, [scriptblock]$stop) {
    $seen = [System.Collections.Generic.HashSet[string]]::new()
    $from = @{}
    $todo = New-Object System.Collections.Generic.Stack[string]
    $todo.Push($p.Key)
    while ($todo.Count -gt 0) {
        $key = $todo.Pop()
        if (-not $seen.Add($key)) { continue }
        $f = Get-Facts $script:procs[$key]
        $said = & $stop $key $f
        if ($said) {
            $way = New-Object System.Collections.Generic.List[string]
            $k = $key
            while ($k -and $k -ne $p.Key) { $way.Insert(0, "$($script:procs[$k].Module).$($script:procs[$k].Name)"); $k = $from[$k] }
            $via = ''
            if ($way.Count -gt 1) { $via = ', by way of ' + (($way | Select-Object -First ($way.Count - 1)) -join ' > ') }
            if ($way.Count -gt 0) { return "$($way[$way.Count - 1]) $said$via" }
            return "it $said"
        }
        foreach ($c in $f.Calls) {
            if (-not $seen.Contains($c)) {
                if (-not $from.ContainsKey($c)) { $from[$c] = $key }
                $todo.Push($c)
            }
        }
    }
    return $null
}

# ---------------------------------------------------------------------------
#  Rule 1: every Function a cell can call is one of four things.
# ---------------------------------------------------------------------------
function Test-CellCanCall($p) {
    foreach ($q in $p.Params) {
        if ($q.Optional -or $q.ParamArray) { continue }
        if ($q.IsArray) { return $false }
        if ($script:cellTypes -notcontains $q.Type.ToLower()) { return $false }
    }
    return $true
}

# The guard at a Function's head: 'first' with the name it gives, 'silent'
# where the first statement is the silent form, 'later' where the guard is
# called and not first, or 'none'.
function Get-GuardAt($p) {
    $first = $true
    for ($j = 0; $j -lt $p.Code.Count; $j++) {
        if ($p.Code[$j].Trim().Length -eq 0) { continue }
        if ($first -and $script:rxSilent.IsMatch($p.Code[$j])) { return @('silent', '') }
        if ($script:rxGuard.IsMatch($p.Code[$j])) {
            if (-not $first) { return @('later', '') }
            $m = $script:rxGuardOf.Match(($script:rxCodeWithTexts.Match($p.Raw[$j]).Value).TrimEnd())
            if ($m.Success) { return @('first', $m.Groups[1].Value) }
            return @('first', '?')
        }
        $first = $false
    }
    return @('none', '')
}

$wsSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$worksheetFunctions, $cmp)
$closedKeys = [System.Collections.Generic.HashSet[string]]::new($cmp)     # Module.name, lower
$rows = New-Object System.Collections.ArrayList                                 # every Function a cell can call
$publicFunctions = 0
$devUnclosed = New-Object System.Collections.Generic.List[string]

foreach ($modName in ($shipStandard + $devStandard)) {
    $mod = $modules[$modName]
    $ships = $shipSet.Contains($modName)
    foreach ($p in $mod.Procs) {
        if ($p.Kind -ne 'Function' -and $p.Kind -ne 'Property Get') { continue }
        $guard = Get-GuardAt $p
        if ($guard[0] -eq 'later') {
            $text = "$($p.Module).$($p.Name) calls the guard, and not as its first statement: after an error handler its refusal would be swallowed"
            if ($ships -or $Strict) { Add-Failure $text } else { $devUnclosed.Add($text) }
        }
        if ($p.Vis -eq 'Private') { continue }
        if ($ships) { $publicFunctions++ }
        if (-not (Test-CellCanCall $p)) { continue }
        $full = "$($p.Module).$($p.Name)"
        $class = $null
        $why = ''
        if ($guard[0] -eq 'first') {
            $class = 'closed'
            if ($guard[1] -cne $p.Name) {
                Add-Failure "$full begins with the guard, which names $($guard[1]): the refusal and the suite's count would name another entry"
            }
            if ($wsSet.Contains($full)) { Add-Failure "$full is a worksheet function and begins with the guard: it would answer no cell" }
            if ($openByWord.Contains($full)) { Add-Failure "$full is closed, and `$openByWord still lists it" }
            if ($silentToCells.Contains($full)) { Add-Failure "$full is closed, and `$silentToCells still lists it" }
            [void]$closedKeys.Add($p.Key)
        } elseif ($guard[0] -eq 'silent') {
            $class = 'silent'
            if (-not ($ships -and $silentToCells.Contains($full))) {
                Add-Failure "$full begins with the silent form, and `$silentToCells does not list it with the reason it is not closed instead"
            }
            if ($wsSet.Contains($full)) { Add-Failure "$full is a worksheet function and begins with the silent form: it would answer no cell" }
            if ($openByWord.Contains($full)) { Add-Failure "$full is silent, and `$openByWord still lists it" }
        } elseif ($ships -and $silentToCells.Contains($full)) {
            $class = 'none'
            Add-Failure "$full is on `$silentToCells and does not begin with the silent form, If VLA_Provenance.VlaACellIsCalling() Then Exit Function: it would answer a cell"
        } elseif ($wsSet.Contains($full)) {
            $class = 'worksheet'
        } else {
            $why = Find-InClosure $p { param($key, $f) $f.Why }
            if (-not $why) {
                $class = 'quiet'
                if ($openByWord.Contains($full)) { Add-Failure "$full is quiet by the scan, and `$openByWord still lists it with a reason it no longer needs" }
            } elseif ($ships -and $openByWord.Contains($full)) {
                $class = 'word'
            } elseif (-not $ships -and $probes.Contains($full)) {
                $class = 'probe'
            } else {
                $class = 'none'
                $text = "$full is none of the five: a cell can call it, it is no worksheet function, it does not begin with the guard or the silent form, and $why"
                if ($ships -or $Strict) { Add-Failure $text } else { $devUnclosed.Add("$full ($why)") }
            }
        }
        [void]$rows.Add([pscustomobject]@{ Proc = $p; Full = $full; Ships = $ships; Class = $class; Why = $why })
    }
}

foreach ($w in $worksheetFunctions) {
    if (-not ($rows | Where-Object { $_.Full -eq $w -and $_.Ships })) { Add-Failure "`$worksheetFunctions lists $w, and the modules that ship hold no such Function a cell can call" }
}
foreach ($w in $openByWord.Keys) {
    if (-not ($rows | Where-Object { $_.Full -eq $w -and $_.Ships })) { Add-Failure "`$openByWord lists $w, and the modules that ship hold no such Function a cell can call" }
}
foreach ($w in $silentToCells.Keys) {
    if (-not ($rows | Where-Object { $_.Full -eq $w -and $_.Ships })) { Add-Failure "`$silentToCells lists $w, and the modules that ship hold no such Function a cell can call" }
}
foreach ($w in $probes.Keys) {
    if (-not ($rows | Where-Object { $_.Full -eq $w -and -not $_.Ships })) { Add-Failure "`$probes lists $w, and the development modules hold no such Function a cell can call" }
}
foreach ($v in $allowedState.Keys) {
    $parts = $v.Split('.')
    if (-not $modules.ContainsKey($parts[0]) -or -not $modules[$parts[0]].PrivateLevel.ContainsKey($parts[1])) {
        Add-Failure "`$allowedState lists $v, which is not a Private module-level variable of that module: only a variable no other module can name may be allowed"
    }
}

# ---------------------------------------------------------------------------
#  Rule 2: no open function reaches a closed one.
# ---------------------------------------------------------------------------
foreach ($r in $rows) {
    if (-not $r.Ships -or $r.Class -notin @('worksheet', 'word', 'quiet')) { continue }
    $self = $r.Proc.Key
    $hit = Find-InClosure $r.Proc { param($key, $f) if ($key -ne $self -and $closedKeys.Contains($key)) { 'is closed to cells' } }
    if ($hit) { Add-Failure "$($r.Full) is open to cells and reaches a closed entry: $hit. A cell that calls it would be refused on the way" }
}

# ---------------------------------------------------------------------------
#  Rule 3: the guard's own shape.
# ---------------------------------------------------------------------------
$guardProc = $procs['VLA_Provenance.vlaclosedtocells']
$ruleProc  = $procs['VLA_Provenance.vlacalleriscell']
if (-not $ruleProc) { $ruleProc = $procs['VLA_Provenance.vlacallerisacell'] }
if (-not $guardProc -or $guardProc.Kind -ne 'Sub' -or $guardProc.Vis -ne 'Public') {
    Add-Failure 'VLA_Provenance holds no Public Sub VlaClosedToCells: the guard is gone'
} else {
    $body = [string]::Join("`n", [string[]]@($guardProc.Raw))
    if ($body -notmatch 'TypeName\(Application\.Caller\)') { Add-Failure 'the guard does not ask TypeName(Application.Caller)' }
    if ($body -notmatch 'RaiseMsg\s+"sec35-closed-to-cells"') { Add-Failure "the guard does not raise the catalogue's sec35-closed-to-cells" }
    if (([string]::Join("`n", [string[]]@($guardProc.Code))) -match '\bOn\s+Error\b') { Add-Failure 'the guard holds an error handler: if Excel cannot say who is calling, the entry must do nothing' }
}
if (-not $ruleProc) {
    Add-Failure 'VLA_Provenance holds no VlaCallerIsACell: the rule of the guard is gone'
} else {
    $body = [string]::Join("`n", [string[]]@($ruleProc.Raw))
    if ($body -notmatch 'StrComp\(callerType,\s*"Range",\s*vbBinaryCompare\)\s*=\s*0') { Add-Failure 'the rule of the guard no longer compares the caller''s type with "Range" exactly' }
}
$askProc = $procs['VLA_Provenance.vlaacelliscalling']
if (-not $askProc -or $askProc.Kind -ne 'Function') {
    Add-Failure "VLA_Provenance holds no Function VlaACellIsCalling: the silent form has nothing to ask"
} else {
    $body = @($askProc.Raw | Where-Object { $_.Trim().Length -gt 0 -and -not $_.TrimStart().StartsWith("'") })
    if ($body.Count -ne 1 -or $body[0].Trim() -cne 'VlaACellIsCalling = VlaCallerIsACell(TypeName(Application.Caller))') {
        Add-Failure "the silent form's question, VlaACellIsCalling, is no longer the guard's rule over TypeName(Application.Caller) and nothing else"
    }
}
# ---------------------------------------------------------------------------
#  Rule 3b: a module that ships hands Excel no text to evaluate.
# ---------------------------------------------------------------------------
$rxEvaluate = New-Object regex '\bEvaluate\s*\(|\bExecuteExcel4Macro\b', $ci
foreach ($evalModule in $shipNames) {
    foreach ($evalProc in $modules[$evalModule].Procs) {
        foreach ($evalLine in $evalProc.Code) {
            if ($rxEvaluate.IsMatch($evalLine)) {
                Add-Failure "$($evalProc.Module).$($evalProc.Name) hands Excel a text to evaluate, where a function closed to cells that the text names would run with no cell calling (SEC.35, Found 8)"
                break
            }
        }
    }
}
if ($shipNames -notcontains 'VLA_Provenance') { Add-Failure "VLA_Provenance is not in VLA_Build.bas's mods array: an add-in built from this tree would ship without the guard" }

# ---------------------------------------------------------------------------
#  Rule 4: Option Private Module.
# ---------------------------------------------------------------------------
$worksheetModules = @($worksheetFunctions | ForEach-Object { $_.Split('.')[0] } | Select-Object -Unique)
$saysPrivate = 0
foreach ($modName in $shipStandard) {
    $mod = $modules[$modName]
    $exempt = ($worksheetModules -contains $modName) -or $notPrivate.Contains($modName)
    if ($mod.PrivateModule) {
        $saysPrivate++
        if ($worksheetModules -contains $modName) { Add-Failure "$modName says Option Private Module and holds a worksheet function, which must stay in Excel's lists" }
        elseif ($notPrivate.Contains($modName)) { Add-Failure "$modName says Option Private Module, and `$notPrivate still lists it with a reason" }
    } elseif (-not $exempt) {
        Add-Failure "$modName does not say Option Private Module, holds no worksheet function, and `$notPrivate gives no reason for it"
    }
}
foreach ($n in $notPrivate.Keys) {
    if ($shipStandard -notcontains $n) { Add-Failure "`$notPrivate lists $n, which is no standard module that ships" }
}

# ---------------------------------------------------------------------------
#  Rule 5: the suite's list is the closed entries of the modules that ship.
# ---------------------------------------------------------------------------
function Get-Letters($p) {
    $out = ''
    foreach ($q in $p.Params) {
        if ($q.Optional -or $q.ParamArray) { continue }
        $t = $q.Type.ToLower()
        if ($t -eq 'string') { $out += 'S' }
        elseif ($script:numberTypes -contains $t) { $out += 'N' }
        elseif ($t -eq 'boolean') { $out += 'B' }
        elseif ($t -eq 'variant') { $out += 'V' }
        elseif ($script:objectTypes -contains $t) { $out += 'O' }
        else { $out += '?' }
    }
    return $out
}

$closedShipped = @($rows | Where-Object { $_.Ships -and $_.Class -eq 'closed' })
$listed = @{}
$listProc = $procs['VLA_Tests_Host.closedentries']
$asked = 0
if (-not $listProc) {
    Add-Failure "VLA_Tests_Host holds no ClosedEntries: the host suite's test of the closed entries has no list to ask from"
} else {
    $firstModule = $null
    foreach ($line in $listProc.Raw) {
        $m = [regex]::Match($line, '^\s*t = t & "([^"]*)" & vbLf\s*$')
        if (-not $m.Success) { continue }
        $parts = $m.Groups[1].Value.Split(' ')
        if (-not $firstModule) { $firstModule = $parts[0] }
        for ($j = 1; $j -lt $parts.Length; $j++) {
            $pair = $parts[$j].Split(':')
            if ($pair.Length -ne 2) { Add-Failure "the suite's list holds an entry this script does not read: $($parts[$j])"; continue }
            if ($listed.ContainsKey($pair[0])) { Add-Failure "the suite's list asks $($pair[0]) twice" }
            $listed[$pair[0]] = @($parts[0], $pair[1])
            $asked++
        }
    }
    $names = @{}
    foreach ($r in $closedShipped) {
        $n = $r.Proc.Name
        if ($names.ContainsKey($n.ToLower())) { Add-Failure "two closed entries share the name $n ($($names[$n.ToLower()]) and $($r.Proc.Module)): a formula names an entry by its name alone" }
        $names[$n.ToLower()] = $r.Proc.Module
        if (-not $listed.ContainsKey($n)) {
            Add-Failure "$($r.Full) is closed and the suite's list does not ask it: add it to VLA_Tests_Host.ClosedEntries as $($n):$(Get-Letters $r.Proc)"
            continue
        }
        if ($listed[$n][0] -ne $r.Proc.Module) { Add-Failure "the suite's list has $n under $($listed[$n][0]), and it is $($r.Proc.Module)'s" }
        $letters = Get-Letters $r.Proc
        if ($listed[$n][1] -cne $letters) { Add-Failure "the suite's list gives $n the letters '$($listed[$n][1])', and its arguments are '$letters'" }
    }
    foreach ($n in $listed.Keys) {
        if (-not ($closedShipped | Where-Object { $_.Proc.Name -eq $n })) { Add-Failure "the suite's list asks $n, which is no closed entry of a module that ships" }
    }
    if ($firstModule -and $modules.ContainsKey($firstModule) -and $modules[$firstModule].PrivateModule) {
        Add-Failure "the suite's list begins in $firstModule, which says Option Private Module: the entries asked first must stand where that statement cannot hide them"
    }
}

$silentShipped = @($rows | Where-Object { $_.Ships -and $_.Class -eq 'silent' } | ForEach-Object { $_.Proc.Name })
$silentProc = $procs['VLA_Tests_Host.silententries']
if (-not $silentProc) {
    Add-Failure "VLA_Tests_Host holds no SilentEntries: the host suite does not ask the silent entries from a cell"
} else {
    $said = @()
    foreach ($line in $silentProc.Raw) {
        $m = [regex]::Match($line, '^\s*SilentEntries = "([^"]*)"\s*$')
        if ($m.Success) { $said = @($m.Groups[1].Value.Split(' ') | Where-Object { $_ }) }
    }
    foreach ($n in $silentShipped) {
        if ($said -cnotcontains $n) { Add-Failure "$n is silent and the suite's list does not ask it: add it to VLA_Tests_Host.SilentEntries" }
    }
    foreach ($n in $said) {
        if ($silentShipped -cnotcontains $n) { Add-Failure "the suite's SilentEntries asks $n, which is no silent entry of a module that ships" }
    }
}

# ---------------------------------------------------------------------------
#  The report.
# ---------------------------------------------------------------------------
$shipped = @($rows | Where-Object { $_.Ships })
$dev     = @($rows | Where-Object { -not $_.Ships })
function Count-Class($set, [string]$class) { return @($set | Where-Object { $_.Class -eq $class }).Count }

Write-Output '=== SEC.35 CELL CALLERS ==='
Write-Output "Standard modules that ship: $($shipStandard.Count) (from VLA_Build.bas's mods array). Public Functions: $publicFunctions; a cell can hand over the arguments of $($shipped.Count)."
Write-Output ("  {0,4}  worksheet functions, meant for cells" -f (Count-Class $shipped 'worksheet'))
Write-Output ("  {0,4}  closed: the guard is their first statement" -f (Count-Class $shipped 'closed'))
Write-Output ("  {0,4}  silent: they leave with no answer when a cell asks" -f (Count-Class $shipped 'silent'))
Write-Output ("  {0,4}  quiet by the scan: nothing reached outside, nothing kept" -f (Count-Class $shipped 'quiet'))
Write-Output ("  {0,4}  open by a written reason" -f (Count-Class $shipped 'word'))
Write-Output ("  {0,4}  none of the five" -f (Count-Class $shipped 'none'))
Write-Output "The host suite's lists ask $asked closed entries (VLA_Tests_Host.ClosedEntries) and $($silentShipped.Count) silent (SilentEntries)."
Write-Output "Option Private Module: $saysPrivate of the $($shipStandard.Count) say it; the others hold a worksheet function or have their reason."
Write-Output "Development modules (in no add-in): $($devStandard.Count). A cell can hand over the arguments of $($dev.Count) Functions: $(Count-Class $dev 'closed') closed, $(Count-Class $dev 'quiet') quiet, $(Count-Class $dev 'probe') a probe."
if ($devUnclosed.Count -gt 0) {
    $word = 'REPORTED, not failed (they are in no add-in; -Strict fails them)'
    Write-Output "  Not closed there, $word`:"
    foreach ($d in $devUnclosed) { Write-Output "    $d" }
}
if ($ShowAll) {
    Write-Output ''
    foreach ($r in ($rows | Sort-Object { -not $_.Ships }, { $_.Full })) {
        $where = 'ships'
        if (-not $r.Ships) { $where = 'dev' }
        $note = ''
        if ($r.Class -eq 'word') { $note = $openByWord[$r.Full] }
        if ($r.Class -eq 'silent') { $note = $silentToCells[$r.Full] }
        Write-Output ("  {0,-5} {1,-9} {2,-52} {3}" -f $where, $r.Class, $r.Full, $note)
    }
}
Write-Output ''
if ($failures.Count -gt 0) {
    foreach ($f in $failures) { Write-Output "  FAIL: $f" }
    Write-Output ''
    Write-Output "FAIL: check_sec35_cell_callers: $($failures.Count) thing(s) wrong. A Function a cell can call is a worksheet function, or begins with VLA_Provenance.VlaClosedToCells, or is silent, or is quiet, or is listed in this script with its reason."
    exit 1
}
Write-Output "OK: check_sec35_cell_callers: every Function a cell can call in the modules that ship is a worksheet function, closed, silent, quiet or open by a written reason; no open one reaches a closed one; the suite asks every closed and every silent entry."
exit 0
