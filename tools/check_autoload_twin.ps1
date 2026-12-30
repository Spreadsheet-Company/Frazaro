<#
check_autoload_twin.ps1 - one rule for Frazaro's entry in Excel's list of
add-ins, written twice and held to one file of cases (SEC.33).

WHY: Excel keeps the add-ins it loads at its start in the registry, a value
an add-in (OPEN, OPEN1, ...), and it owns those values: it writes an entry
again in a form of its own, in quotes and sometimes behind a switch such as
/R, when a person unticks and ticks the add-in. Frazaro reads that list in
two places, the installer's Pascal (installer\autoload.iss) and the add-in's
VBA (src\VLA_IDE.bas), and until SEC.33 both compared a value with the
add-in's path exactly. An entry Excel had written again was then never
found: an uninstall took the file and left the entry, and Excel said at
every start that it could not find the add-in. A delete from the middle of
the list also left a name missing, where Excel stops reading.

The rule is five functions of text (what a value names, whether it names
the add-in, the list with the add-in taken out, where a new entry goes, a
place's name). Two languages cannot share code, so they share their cases:
scripts\autoload.txt, a line a case with its answer. The VBA is held to it
by TestAutoLoadRule in VLA_Tests.bas, which the owner runs in Excel; the
Pascal by installer\autoload_test.iss, a Setup that installs nothing, which
this check compiles and runs with -Run. A copy that drifts fails a case.

What is checked always, reading files alone:
  1. scripts\autoload.txt is well formed: ASCII, every case of a known kind
     with its fields, every {U+XXXX} whole, no case twice, and no fewer
     cases than the floors below.
  2. installer\autoload.iss defines the rule's five functions, each once.
  3. installer\Frazaro.iss includes it, registers and unregisters through
     it, asks for Excel to be closed before an uninstall changes anything,
     and makes no registry call of its own. What its uninstall deletes
     beyond Setup's own record is a file by its name or a folder only when
     nothing is left in it, never a folder with what it holds and never a
     file by a pattern; the console's history and the install folder are
     among those named; and each install writes the uninstaller's record
     anew, so that an older Setup's "delete the folder with everything in
     it" is not kept by an upgrade. The uninstall's closing line, which
     says what of a person's own was left (installer\closing.iss), is
     included once and called once, with the two folders it looks in, at
     the uninstall's last step; its file calls nothing that writes,
     deletes or runs; and it knows as Frazaro's own every file the script
     installs into those folders or deletes there by name, so that a file
     of Frazaro's is never told to a person as theirs.
  4. installer\autoload_test.iss includes it and can change nothing: no
     section that installs, no call that writes, deletes or runs.
  5. src\VLA_IDE.bas defines the same five; the two procedures that are
     handed the registry call them, each a Sub; the two entries the ribbon
     calls take no path and hand those the add-in's own file, their one
     caller in the module (SEC.35: an entry that took a path would write
     any file into the list for whoever reached it by its name); and both
     copies read the same number of places.
  6. src\VLA_Tests.bas runs TestAutoLoadRule over the file, and the count
     it requires is the file's.
  7. installer\build_installer.ps1 runs this check with -Run, so that no
     installer is built from a rule that fails a case.

With -Run, also: the test program is compiled by ISCC into target\autoload
and run over the cases, and its last line must be PASS with the file's
count. That needs Inno Setup 6, so run_checks.ps1 and CI run the first
form, and the build of an installer the second. The program is not signed
and is never shipped; a PC whose policy blocks an unsigned program says so
here and the build stops.

House style (tools/check_*.ps1): PowerShell 5.1, host-independent, nothing
discovered that is not also pinned. Exit 0 clean, exit 1 with the reasons.

Usage:  powershell -File tools\check_autoload_twin.ps1
        powershell -File tools\check_autoload_twin.ps1 -Run [-IsccPath <path>]
        powershell -File tools\check_autoload_twin.ps1 -Root <a tree>     # testability: a scratch copy
#>
param(
    [switch]$Run,
    [string]$IsccPath = "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe",
    [string]$Root = ''
)

$ErrorActionPreference = 'Stop'
if ($Root -eq '') { $Root = Split-Path -Parent $PSScriptRoot }

$casesFile = Join-Path $Root 'scripts\autoload.txt'
$ruleFile  = Join-Path $Root 'installer\autoload.iss'
$issFile   = Join-Path $Root 'installer\Frazaro.iss'
$closingFile = Join-Path $Root 'installer\closing.iss'
$testFile  = Join-Path $Root 'installer\autoload_test.iss'
$buildFile = Join-Path $Root 'installer\build_installer.ps1'
$ideFile   = Join-Path $Root 'src\VLA_IDE.bas'
$testsFile = Join-Path $Root 'src\VLA_Tests.bas'

# The floors: the cases the file held when each was last raised. A case
# taken out fails here; raise a floor with the cases that raise it.
# 2026-12-18, SEC.33: 106 cases (target 27, names 40, plan 21, slot 13, place 5).
$floorTotal = 106
$floorKind = [ordered]@{ target = 27; names = 40; plan = 21; slot = 13; place = 5 }
# How many fields a case of each kind has, its kind among them.
$fieldsOf = @{ target = 3; names = 5; plan = 5; slot = 5; place = 3 }
# A case is read to the letter, as its two readers read it: PowerShell's
# own comparisons and tables pass over a letter's case, so the ones below
# are the exact kind (-ceq, -cnotmatch, an ordinal table).
$kinds = @('target', 'names', 'plan', 'slot', 'place')

$failures = New-Object System.Collections.Generic.List[string]

function Read-Text([string]$path) {
    if (-not (Test-Path -LiteralPath $path)) {
        $failures.Add("$path is missing")
        return ''
    }
    return [IO.File]::ReadAllText($path)
}

# A source's lines without its comments: a line that begins with ; or //
# in Inno Setup's script, with ' in VBA.
function Get-CodeLines([string]$text, [string]$language) {
    $kept = New-Object System.Collections.Generic.List[string]
    foreach ($line in ($text -split "`r?`n")) {
        $t = $line.TrimStart()
        if ($language -eq 'iss' -and ($t.StartsWith(';') -or $t.StartsWith('//'))) { continue }
        if ($language -eq 'vba' -and $t.StartsWith("'")) { continue }
        $kept.Add($line)
    }
    return ,$kept.ToArray()
}

function Count-Matches([string[]]$lines, [string]$pattern) {
    $n = 0
    foreach ($line in $lines) { if ($line -match $pattern) { $n++ } }
    return $n
}

# ---- 1. the cases ----
$caseCount = 0
$kindCount = @{ target = 0; names = 0; plan = 0; slot = 0; place = 0 }
if (-not (Test-Path -LiteralPath $casesFile)) {
    $failures.Add("$casesFile is missing")
} else {
    $bytes = [IO.File]::ReadAllBytes($casesFile)
    $past = 0
    $returns = 0
    foreach ($b in $bytes) {
        if ($b -gt 127) { $past++ }
        if ($b -eq 13) { $returns++ }
    }
    if ($past -gt 0) { $failures.Add("scripts\autoload.txt holds $past byte(s) past ASCII: a character past ASCII is written {U+XXXX}, so that both readers read the same file") }
    if ($returns -gt 0) { $failures.Add("scripts\autoload.txt holds $returns carriage return(s): it is kept with line feeds alone") }
    $seen = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::Ordinal)
    $lineNo = 0
    foreach ($raw in ([Text.Encoding]::ASCII.GetString($bytes) -split "`n")) {
        $lineNo++
        $line = $raw.Trim()
        if ($line -eq '' -or $line.StartsWith('#')) { continue }
        $caseCount++
        $where = "scripts\autoload.txt line $lineNo"
        if ($seen.ContainsKey($line)) {
            $failures.Add("${where}: the same case as line $($seen[$line])")
        } else {
            $seen[$line] = $lineNo
        }
        # Every brace opens a whole {U+XXXX}.
        $marks = [regex]::Matches($line, '\{').Count
        $whole = [regex]::Matches($line, '\{U\+[0-9A-Fa-f]{4}\}').Count
        if ($marks -ne $whole) { $failures.Add("${where}: a brace that does not open a whole {U+XXXX}, four hexadecimal digits") }
        $fields = @($line.Split('|') | ForEach-Object { $_.Trim() })
        $kind = $fields[0]
        if ($kinds -cnotcontains $kind) {
            $failures.Add("${where}: '$kind' is no kind of case (target, names, plan, slot, place)")
            continue
        }
        $kindCount[$kind]++
        if ($fields.Count -ne $fieldsOf[$kind]) {
            $failures.Add("${where}: a $kind case has $($fieldsOf[$kind]) fields and this line has $($fields.Count)")
            continue
        }
        $lists = @()
        if ($kind -ceq 'names' -and $fields[4] -cne 'yes' -and $fields[4] -cne 'no') {
            $failures.Add("${where}: a names case ends in yes or no")
        }
        if ($kind -ceq 'plan') { $lists = @($fields[3], $fields[4]) }
        if ($kind -ceq 'slot') {
            $lists = @($fields[3])
            if ($fields[4] -cne 'already' -and $fields[4] -cnotmatch '^[0-9]{1,3}$') {
                $failures.Add("${where}: a slot case ends in a number or in already")
            }
        }
        if ($kind -ceq 'place') {
            if ($fields[1] -cnotmatch '^[0-9]{1,3}$') { $failures.Add("${where}: a place case's second field is a number") }
            if ($fields[2] -cnotmatch '^OPEN[0-9]*$') { $failures.Add("${where}: a place case's third field is a value's name, OPEN or OPEN and a number") }
        }
        foreach ($list in $lists) {
            foreach ($item in $list.Split(';')) {
                if ($item.Trim() -eq '') { $failures.Add("${where}: a list with an empty place in it; no value is written -") }
            }
        }
    }
    if ($caseCount -lt $floorTotal) {
        $failures.Add("scripts\autoload.txt holds $caseCount cases and the floor is ${floorTotal}: a case was taken out")
    }
    foreach ($kind in $floorKind.Keys) {
        if ($kindCount[$kind] -lt $floorKind[$kind]) {
            $failures.Add("scripts\autoload.txt holds $($kindCount[$kind]) $kind cases and the floor is $($floorKind[$kind])")
        }
    }
}

# ---- 2. the installer's rule ----
$ruleCode = Get-CodeLines (Read-Text $ruleFile) 'iss'
foreach ($name in @('AutoLoadTarget', 'AutoLoadNames', 'AutoLoadPlan', 'AutoLoadSlot', 'AutoLoadSlotName')) {
    $n = Count-Matches $ruleCode ("^(function|procedure) $name\(")
    if ($n -ne 1) { $failures.Add("installer\autoload.iss defines $name $n time(s), not once") }
}
$pascalLast = ''
foreach ($line in $ruleCode) {
    if ($line -match '^\s*AutoLoadLast\s*=\s*([0-9]+)\s*;') { $pascalLast = $Matches[1] }
}
if ($pascalLast -eq '') { $failures.Add("installer\autoload.iss: no 'AutoLoadLast = <n>;' constant, the last place it reads") }

# ---- 3. the installer ----
$issCode = Get-CodeLines (Read-Text $issFile) 'iss'
if ((Count-Matches $issCode '^\s*#include\s+"autoload\.iss"\s*$') -ne 1) {
    $failures.Add('installer\Frazaro.iss does not include "autoload.iss" exactly once')
}
foreach ($call in @('AutoLoadRegisterOps', 'AutoLoadUninstallOps', 'AutoLoadRun', 'AutoLoadExcelClosed')) {
    if ((Count-Matches $issCode ($call + '\(')) -lt 1) {
        $failures.Add("installer\Frazaro.iss never calls ${call}: the install and the uninstall go through autoload.iss")
    }
}
# Excel closed is asked at the uninstaller's first step, before anything
# is changed: the line that asks stands under usAppMutexCheck.
$asksAt = -1
$stepAt = -1
for ($i = 0; $i -lt $issCode.Count; $i++) {
    if ($issCode[$i] -match 'CurUninstallStep\s*=\s*usAppMutexCheck') { $stepAt = $i }
    if ($issCode[$i] -match 'AutoLoadExcelClosed\(' -and $asksAt -lt 0) { $asksAt = $i }
}
if ($stepAt -lt 0 -or $asksAt -lt $stepAt -or ($asksAt - $stepAt) -gt 3) {
    $failures.Add('installer\Frazaro.iss does not ask for Excel to be closed at usAppMutexCheck, the step before an uninstall changes anything')
}
if ((Count-Matches $issCode '(?i)\bReg(Write|Delete|Query|ValueExists|KeyExists|GetValueNames|GetSubkeyNames)\w*\s*\(') -gt 0) {
    $failures.Add('installer\Frazaro.iss calls the registry itself: every read and change of Excel''s list is autoload.iss''s, where the cases hold it')
}
if ((Count-Matches $issCode '(?i)Existing\s*=\s*XlamPath') -gt 0) {
    $failures.Add('installer\Frazaro.iss compares a value with the add-in''s path exactly, which misses an entry Excel wrote again')
}
# What an uninstall deletes beyond Setup's own record of what it installed:
# a file by its name, and a folder only when nothing is left in it. Until
# 2026-12-28 the one line was "Type: filesandordirs; Name: {app}", which
# deleted the install folder with everything in it, a person's own files
# among Frazaro's. A pattern would delete files no one named. An install
# deletes nothing by the same rule.
$deleteSection = ''
$namesHistory = 0
$namesFolder = 0
foreach ($line in $issCode) {
    if ($line -match '^\s*\[(\w+)\]\s*$') { $deleteSection = $Matches[1]; continue }
    if ($deleteSection -ne 'UninstallDelete' -and $deleteSection -ne 'InstallDelete') { continue }
    $written = $line.Trim()
    if ($written -eq '') { continue }
    $deleteType = ''
    $deleteName = ''
    if ($written -match '(?i)\bType\s*:\s*(\w+)') { $deleteType = $Matches[1] }
    if ($written -match '(?i)\bName\s*:\s*"([^"]*)"') { $deleteName = $Matches[1] }
    if ($deleteType -ne 'files' -and $deleteType -ne 'dirifempty') {
        $failures.Add("installer\Frazaro.iss, [$deleteSection]: '$written' is neither 'Type: files' nor 'Type: dirifempty': a file is deleted by its name and a folder only when nothing is left in it, never a folder with what a person put in it")
    } elseif ($deleteName -eq '' -or $deleteName -match '[*?]') {
        $failures.Add("installer\Frazaro.iss, [$deleteSection]: '$written' does not name one file or one folder: a pattern deletes files no one named")
    } elseif ($deleteSection -eq 'UninstallDelete') {
        if ($deleteType -eq 'files' -and $deleteName -eq '{userappdata}\Frazaro\history.txt') { $namesHistory++ }
        if ($deleteType -eq 'dirifempty' -and $deleteName -eq '{app}') { $namesFolder++ }
    }
}
if ($namesHistory -ne 1) {
    $failures.Add('installer\Frazaro.iss, [UninstallDelete]: no one line ''Type: files; Name: "{userappdata}\Frazaro\history.txt"'': the console''s history is the add-in''s own file in the person''s folder, and nothing else removes it at an uninstall')
}
if ($namesFolder -ne 1) {
    $failures.Add('installer\Frazaro.iss, [UninstallDelete]: no one line ''Type: dirifempty; Name: "{app}"'': a folder that stood before the install is in no record of Setup''s, and would be left behind empty')
}
# Setup adds to an older install's record of what to remove unless it is
# told otherwise, and every Setup before 2026-12-28 recorded the delete of
# the whole folder: an upgrade that kept that record would still make it.
if ((Count-Matches $issCode '(?i)^\s*UninstallLogMode\s*=\s*overwrite\s*$') -ne 1) {
    $failures.Add('installer\Frazaro.iss does not say UninstallLogMode=overwrite once: an upgrade would keep an older Setup''s record, which deletes the install folder with everything in it')
}
# The closing line (2026-12-28): since the narrower delete a person's own
# files stay in the folder, and Setup's last words are the same whether the
# folder went or stayed, so the uninstall's last box says which files it
# left and where. It is said once, after Setup's own last words, which is
# the step usDone, about the folder Setup installed into and the person's
# folder of Frazaro's.
$closingCode = Get-CodeLines (Read-Text $closingFile) 'iss'
if ((Count-Matches $issCode '^\s*#include\s+"closing\.iss"\s*$') -ne 1) {
    $failures.Add('installer\Frazaro.iss does not include "closing.iss" exactly once: an uninstall that leaves a person''s files would say nothing of them')
}
if ((Count-Matches $closingCode '^procedure ClosingSay\(') -ne 1) {
    $failures.Add('installer\closing.iss does not define procedure ClosingSay once')
}
$sayCall = "ClosingSay(ExpandConstant('{app}'), ExpandConstant('{userappdata}\Frazaro'));"
$sayStep = ''
$sayUnder = ''
$sayCount = 0
$sayAsWritten = 0
foreach ($line in $issCode) {
    if ($line -match 'CurUninstallStep\s*=\s*(us\w+)') { $sayStep = $Matches[1] }
    if ($line -match 'ClosingSay\s*\(') {
        $sayCount++
        if ($line.Trim() -ceq $sayCall) { $sayAsWritten++ }
        $sayUnder = $sayStep
    }
}
if ($sayCount -ne 1 -or $sayAsWritten -ne 1) {
    $failures.Add("installer\Frazaro.iss does not call the closing line once, as '$sayCall': the folder Setup installed into and the person's folder of Frazaro's are the two it looks in")
} elseif ($sayUnder -cne 'usDone') {
    $failures.Add("installer\Frazaro.iss calls the closing line under '$sayUnder', not under usDone: it is said after Setup's own last words, when everything the uninstall removes is gone")
}
# It reads names and says them, and nothing more.
if ((Count-Matches $closingCode '(?i)\b(Reg\w+|DeleteFile|DelTree|RemoveDir|RenameFile|FileCopy|Exec|ShellExec\w*|ExecAsOriginalUser|SaveStringToFile|SaveStringsToFile|SaveStringsToUTF8File|CreateDir|ForceDirectories|SetIni\w+|DeleteIni\w+|CreateOleObject|CreateShellLink)\s*\(') -gt 0) {
    $failures.Add('installer\closing.iss calls something that writes, deletes or runs: the closing line reads the names of files and says them, and changes nothing')
}
# What it calls a person's own is every file in the two folders that is
# not Frazaro's, so it must know Frazaro's: each file the script installs
# into one of the two, and each it deletes there by name. A name missing
# from its list is a file of Frazaro's told to a person as theirs, on the
# day an uninstall cannot remove it.
$closingAll = $closingCode -join "`n"
$ownSection = ''
foreach ($line in $issCode) {
    if ($line -match '^\s*\[(\w+)\]\s*$') { $ownSection = $Matches[1]; continue }
    $ownPlace = ''
    if ($ownSection -eq 'Files' -and $line -match '(?i)\bDestDir\s*:\s*"([^"]*)"') {
        $ownFolder = $Matches[1]
        $ownName = ''
        if ($line -match '(?i)\bDestName\s*:\s*"([^"]*)"') {
            $ownName = $Matches[1]
        } elseif ($line -match '(?i)\bSource\s*:\s*"([^"]*)"') {
            $ownName = ($Matches[1] -split '[\\/]')[-1]
        }
        $ownPlace = "$ownFolder\$ownName"
    } elseif ($ownSection -eq 'UninstallDelete' -and $line -match '(?i)\bType\s*:\s*files\b') {
        if ($line -match '(?i)\bName\s*:\s*"([^"]*)"') { $ownPlace = $Matches[1] }
    }
    if ($ownPlace -eq '') { continue }
    $ownRest = ''
    foreach ($ownHead in @('{app}\', '{userappdata}\Frazaro\')) {
        if ($ownPlace.StartsWith($ownHead, [StringComparison]::OrdinalIgnoreCase)) { $ownRest = $ownPlace.Substring($ownHead.Length) }
    }
    # A place outside the two folders is one the closing line never looks in.
    if ($ownRest -eq '') { continue }
    if (-not $closingAll.Contains("'" + $ownRest.ToLowerInvariant() + "'")) {
        $failures.Add("installer\closing.iss does not know '$ownRest', which installer\Frazaro.iss names under [$ownSection]: the closing line would tell a person that a file of Frazaro's is their own. Write the name, in small letters, into ClosingOwnInApp or ClosingOwnInProfile")
    }
}

# ---- 4. the test program ----
$testCode = Get-CodeLines (Read-Text $testFile) 'iss'
if ((Count-Matches $testCode '^\s*#include\s+"autoload\.iss"\s*$') -ne 1) {
    $failures.Add('installer\autoload_test.iss does not include "autoload.iss" exactly once: it must run the installer''s own rule')
}
foreach ($section in @('Files', 'Dirs', 'Registry', 'INI', 'Icons', 'Run', 'UninstallRun', 'InstallDelete', 'UninstallDelete')) {
    if ((Count-Matches $testCode ("(?i)^\s*\[$section\]")) -gt 0) {
        $failures.Add("installer\autoload_test.iss has a [$section] section: the test program installs nothing")
    }
}
if ((Count-Matches $testCode '(?i)\b(AutoLoadRun|RegWrite\w*|RegDelete\w*|DeleteFile|DelTree|RemoveDir|RenameFile|FileCopy|Exec|ShellExec|ExecAsOriginalUser|ShellExecAsOriginalUser)\s*\(') -gt 0) {
    $failures.Add('installer\autoload_test.iss calls something that writes, deletes or runs: the test program lists changes and makes none')
}
if ((Count-Matches $testCode '(?i)^\s*Uninstallable\s*=\s*no\s*$') -ne 1 -or (Count-Matches $testCode '(?i)^\s*CreateAppDir\s*=\s*no\s*$') -ne 1) {
    $failures.Add('installer\autoload_test.iss must say Uninstallable=no and CreateAppDir=no: it leaves nothing on a PC')
}

# ---- 5. the add-in's rule ----
$ideText = Read-Text $ideFile
$ideCode = Get-CodeLines $ideText 'vba'
$vbaRule = [ordered]@{
    VlaIdeAutoLoadTarget = 'Function'
    VlaIdeAutoLoadNames  = 'Function'
    VlaIdeAutoLoadPlan   = 'Sub'
    VlaIdeAutoLoadSlot   = 'Function'
    VlaIdeAutoLoadPlace  = 'Function'
}
foreach ($name in $vbaRule.Keys) {
    $n = Count-Matches $ideCode ("^Public $($vbaRule[$name]) $name\(")
    if ($n -ne 1) { $failures.Add("src\VLA_IDE.bas defines Public $($vbaRule[$name]) $name $n time(s), not once") }
}
# The body of a procedure: its lines from its first to its End.
function Get-Body([string[]]$lines, [string]$name) {
    $body = New-Object System.Collections.Generic.List[string]
    $inside = $false
    foreach ($line in $lines) {
        if (-not $inside -and $line -match "^(Public |Private )?(Sub|Function) $name\(") { $inside = $true }
        if ($inside) {
            $body.Add($line)
            if ($line -match '^End (Sub|Function)\s*$') { break }
        }
    }
    return ,$body.ToArray()
}
# The two procedures that are handed the registry: each asks the rule.
$register = Get-Body $ideCode 'VlaIdeAutoLoadRegisterIn'
if ((Count-Matches $register 'VlaIdeAutoLoadSlot\(') -lt 1) {
    $failures.Add('src\VLA_IDE.bas: VlaIdeAutoLoadRegisterIn does not ask VlaIdeAutoLoadSlot where its entry goes')
}
$unregister = Get-Body $ideCode 'VlaIdeAutoLoadUnregisterIn'
if ((Count-Matches $unregister 'VlaIdeAutoLoadPlan\s') -lt 1) {
    $failures.Add('src\VLA_IDE.bas: VlaIdeAutoLoadUnregisterIn does not take its entries out by VlaIdeAutoLoadPlan')
}
# SEC.35: the two entries the ribbon calls take no path, whoever calls
# them, and each hands its procedure the add-in's own file and answers
# what the procedure answered. The procedure's first parameter is the
# object that reads and writes the registry, which no text can carry, and
# it is a Sub, which a formula is not thought to reach; its entry is its
# one caller in the module.
$entries = [ordered]@{
    VlaRegisterForAutoLoad = 'VlaIdeAutoLoadRegisterIn'
    VlaUnregisterAutoLoad  = 'VlaIdeAutoLoadUnregisterIn'
}
foreach ($name in $entries.Keys) {
    $worker = $entries[$name]
    if ((Count-Matches $ideCode ("^Public Function $name\(\) As Boolean\s*$")) -ne 1) {
        $failures.Add("src\VLA_IDE.bas: $name is not once 'Public Function $name() As Boolean': the entry takes no path, so that nothing which reaches it by its name can name a file (SEC.35)")
    }
    if ((Count-Matches $ideCode ("^Public Sub $worker\(ByVal sh As Object, ByVal targetPath As String, ByRef changed As Boolean\)\s*$")) -ne 1) {
        $failures.Add("src\VLA_IDE.bas: $worker is not once a Public Sub handed the registry as an object, a path and its answer: the object so that no text can carry a path to it, a Sub since a formula is not thought to reach one (SEC.35)")
    }
    $entry = Get-Body $ideCode $name
    if ((Count-Matches $entry ("^\s+$worker sh, ThisWorkbook\.FullName, changed\s*$")) -ne 1) {
        $failures.Add("src\VLA_IDE.bas: $name does not hand $worker the add-in's own file, ThisWorkbook.FullName, once")
    }
    if ((Count-Matches $entry ("^\s+$name = changed\s*$")) -ne 1) {
        $failures.Add("src\VLA_IDE.bas: $name does not answer what $worker answered ('$name = changed'), which is what the ribbon tells a person")
    }
    $named = Count-Matches $ideCode ("\b$worker\b")
    if ($named -ne 2) {
        $failures.Add("src\VLA_IDE.bas names $worker on $named line(s) of code, not two: its definition, and its one caller, $name, which hands it the add-in's own file")
    }
}
if ((Count-Matches $ideCode '(?i)\bexisting\s*=\s*targetPath\b') -gt 0) {
    $failures.Add('src\VLA_IDE.bas compares a value with the add-in''s path exactly, which misses an entry Excel wrote again')
}
$vbaLast = ''
foreach ($line in $ideCode) {
    if ($line -match '^Private Const AUTOLOAD_LAST As Long = ([0-9]+)\s*$') { $vbaLast = $Matches[1] }
}
if ($vbaLast -eq '') { $failures.Add("src\VLA_IDE.bas: no 'Private Const AUTOLOAD_LAST As Long = <n>' line, the last place it reads") }
if ($vbaLast -ne '' -and $pascalLast -ne '' -and $vbaLast -ne $pascalLast) {
    $failures.Add("the add-in reads the places to OPEN$vbaLast and the installer to OPEN${pascalLast}: both read the same list")
}

# ---- 6. the add-in's test ----
$testsCode = Get-CodeLines (Read-Text $testsFile) 'vba'
if ((Count-Matches $testsCode '^Private Sub TestAutoLoadRule\(\)') -ne 1) {
    $failures.Add('src\VLA_Tests.bas does not define Private Sub TestAutoLoadRule() once')
}
if ((Count-Matches $testsCode '^\s+TestAutoLoadRule\s*$') -ne 1) {
    $failures.Add('src\VLA_Tests.bas does not run TestAutoLoadRule exactly once (a line of VlaSelfTest''s list)')
}
$ruleTest = Get-Body $testsCode 'TestAutoLoadRule'
if ((Count-Matches $ruleTest 'FindDevFile\("autoload\.txt"\)') -lt 1) {
    $failures.Add('src\VLA_Tests.bas: TestAutoLoadRule does not read scripts\autoload.txt, the file the installer is held to')
}
$required = ''
foreach ($line in $ruleTest) {
    if ($line -match '^\s*Const AUTOLOAD_CASES As Long = ([0-9]+)\s*$') { $required = $Matches[1] }
}
if ($required -eq '') {
    $failures.Add("src\VLA_Tests.bas: TestAutoLoadRule has no 'Const AUTOLOAD_CASES As Long = <n>' line, the count it requires of the file")
} elseif ([int]$required -ne $caseCount) {
    $failures.Add("src\VLA_Tests.bas requires $required cases of scripts\autoload.txt, which holds ${caseCount}: a file cut short must fail in Excel too")
}

# ---- 7. the installer's build ----
$buildCode = @((Read-Text $buildFile) -split "`r?`n" | Where-Object { -not $_.TrimStart().StartsWith('#') })
if ((Count-Matches $buildCode 'check_autoload_twin\.ps1') -lt 1 -or (Count-Matches $buildCode "'-Run'") -lt 1) {
    $failures.Add('installer\build_installer.ps1 does not run tools\check_autoload_twin.ps1 with -Run before it builds')
}

# ---- -Run: the installer's rule, compiled and run over the cases ----
$ran = ''
if ($Run -and $failures.Count -eq 0) {
    if (-not (Test-Path -LiteralPath $IsccPath)) {
        $failures.Add("ISCC.exe not found at $IsccPath - install Inno Setup 6, or pass -IsccPath")
    } else {
        $outDir = Join-Path $Root 'target\autoload'
        New-Item -ItemType Directory -Force $outDir | Out-Null
        $exe = Join-Path $outDir 'autoload_test.exe'
        $said = Join-Path $outDir 'cases.txt'
        foreach ($old in @($exe, $said)) {
            if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Force }
        }
        & $IsccPath /Q "/O$outDir" $testFile
        if ($LASTEXITCODE -ne 0) {
            $failures.Add("ISCC.exe exited $LASTEXITCODE compiling installer\autoload_test.iss")
        } elseif (-not (Test-Path -LiteralPath $exe)) {
            $failures.Add("ISCC reported success but $exe is not there")
        } else {
            try {
                # The program answers "no" to Setup starting, so its exit
                # code is 1 always: the file is the answer.
                $p = Start-Process -FilePath $exe -ArgumentList @('/VERYSILENT', '/SUPPRESSMSGBOXES', "/cases=$casesFile", "/out=$said") -Wait -PassThru
            } catch {
                $failures.Add("the test program could not be started (a policy such as Smart App Control blocks an unsigned program): $($_.Exception.Message)")
            }
            if ($failures.Count -eq 0) {
                if (-not (Test-Path -LiteralPath $said)) {
                    $failures.Add("the test program wrote no file ($said)")
                } else {
                    $lines = @(Get-Content -LiteralPath $said -Encoding UTF8 | Where-Object { $_.Trim() -ne '' })
                    $last = if ($lines.Count -gt 0) { $lines[-1] } else { '' }
                    if ($last -ne "PASS $caseCount cases") {
                        $failures.Add("the installer's rule did not pass the cases: its last line is '$last', and 'PASS $caseCount cases' was required")
                        foreach ($line in ($lines | Select-Object -First 12)) { $failures.Add("  $line") }
                    } else {
                        $ran = "; the installer's rule compiled and run: $last"
                    }
                }
            }
        }
    }
}

if ($failures.Count -gt 0) {
    $problems = @($failures | Where-Object { -not $_.StartsWith('  ') }).Count
    Write-Output "FAIL: $problems problem(s)"
    foreach ($f in $failures) { Write-Output "  $f" }
    exit 1
}
$shape = "$caseCount cases (target $($kindCount['target']), names $($kindCount['names']), plan $($kindCount['plan']), slot $($kindCount['slot']), place $($kindCount['place']))"
Write-Output "OK: one rule in two copies held to scripts\autoload.txt, $shape; the add-in's test requires $required$ran"
exit 0
