<#
release.ps1 - the "Push" step of Scope -> Implement -> Test -> Build -> Push.

One command cuts a release: verifies the tree is in a releasable state, runs
every static ratchet, tags, pushes main and the tag, and publishes a GitHub
release carrying the two edition add-ins with notes taken from
docs/RELEASES.md. Cadence (owner decision, 2026-09-07): a 0.5.N patch release
at the end of each working day, a 0.N.0 minor release at the end of each
week, security and safety fixes front-loaded into the patches. SD-14's
MAJOR.MINOR.PATCH numbering is unchanged; this only fixes the tempo.

What it verifies before touching the remote, in order:
  1. Run from the repository root, on main, with a clean tree, in sync.
  2. VLA_RELEASE_VERSION in src/VLA.bas equals -Version (DI.3a: bumped by
     hand, at release, and nowhere else).
  3. Tag v<Version> does not already exist, locally or on origin.
  4. docs/RELEASES.md has a "## <Version>" section - the release notes are
     written before the release, never after.
  5. Every tools/check_*.ps1 exits 0.
  6. Frazaro_English.xlam and Frazaro_Espanol.xlam exist beside this
     repository's root and are newer than every file under src/ and
     scripts/ - i.e. VlaBuildAddin ran after the last source edit.
  7. -Locked was passed: the owner's attestation that both .xlam VBA
     projects were locked in the VBE (DEPLOY.md, "Building the add-in",
     step 4). VBA offers no API to check this, so the switch IS the check.
  8. -Signed was passed: the same kind of attestation, that both .xlam VBA
     projects were signed in the VBE (DEPLOY.md, "Building the add-in",
     step 5). Signing joined the standard sequence on 2026-09-08 (owner
     decision) because it is the only step that changes what a DOWNLOADER
     sees - unsigned gives them a bare Enable/Disable Macros modal, signed
     offers "Trust all from publisher" and every later launch is silent.
     Deliberately a SECOND switch rather than folding into -Locked: they
     are two distinct manual acts on the same two files, and one flag
     standing for both would let attesting to one silently attest to the
     other. VBProject's COM interface carries no signing member either
     (enumerated live, DEPLOY.md), so this is a record, not a check.
  9. installer\output\FrazaroSetup.exe exists, is newer than
     Frazaro_English.xlam (it embeds that file), installer\version.iss
     declares -Version, and the .exe carries the Authenticode signature
     installer\signer.psd1 expects. Unlike 7 and 8 this is a CHECK, not a
     record - an .exe signature is readable, so a switch here would be a
     needless weakening. Added 2026-09-08 after 0.5.0, 0.5.1 and 0.5.2 all
     shipped the add-ins alone: the installer was not named in the day-end
     sequence and this script did not know it existed, so it could not
     miss it. installer\build_installer.ps1 is the one command that
     satisfies this check; the installer is uploaded as a third asset.
     Since DI.7 (2026-12-18) the signer is described in one place,
     signer.psd1, and read through installer\sign_installer.ps1, the
     script that signed the file: this check compared the signer's name
     with a text of its own, which any certificate made with that name
     carries. The uninstaller packed inside the .exe cannot be read from
     here; Inno Setup signs it at every compile while Frazaro.iss names a
     sign tool and asks for it, so those two lines are held too.
 10. Every sentence the last release read is read the same way now (SD-4:
     a shipped spelling keeps its meaning). tools\spellings_kept.ps1 asks
     it: the phrasebooks the distro manifests named at the last release's
     tag, each shape of each rule made a sentence and each proof's, read
     again by the phrasebooks as they stand, and none `changed` and none
     `lost`; and, from the first tag that holds the add-in's readings
     (scripts/polyglotta/english_readings.txt), every sentence recorded
     there, which is what sees a change to the engine. The program the
     last release shipped is asked too (scripts/instructions.txt at its
     tag): translated by the door as it is built now, each row as the tag
     recorded it (scripts/instructions_golden.vla), which sees a change to
     the engine at the first release that makes one; and no line of it
     gone from this tree's, since the corpus only grows. A macro written
     again is named and fails nothing, and what the program compiles to
     is shown beside what the tag recorded
     (scripts/instructions_golden.vba), shown and not judged. A change
     that is meant is written in scripts/spellings_changed.txt, the rows
     the script finds (-RowsTo <file> writes them out) under the release
     compared and a reason, a line gone from the program with the
     sentence to write instead; such a row fails nothing and is counted
     in the verdict, which this script prints, and no other is excused.
     Added 2026-12-28: the proofs held the sentences somebody wrote down,
     and nothing at a release asked the rest. It needs the door built
     after the last edit to the crates (cargo build -p frazaro), and says
     so where it is not.

Usage:
  powershell -File tools\release.ps1 -Version 0.5.3 -Locked -Signed
  powershell -File tools\release.ps1 -Version 0.5.3 -Locked -Signed -DryRun
#>
param(
    [Parameter(Mandatory = $true)][string]$Version,
    [switch]$Locked,
    [switch]$Signed,
    [switch]$DryRun,
    [string]$Repo = 'Spreadsheet-Company/Frazaro'
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$fail = New-Object System.Collections.Generic.List[string]

if ($Version -notmatch '^\d+\.\d+\.\d+$') { $fail.Add("version '$Version' is not MAJOR.MINOR.PATCH (SD-14)") }
$tag = "v$Version"

# 1. repository state
$branch = (git rev-parse --abbrev-ref HEAD).Trim()
if ($branch -ne 'main') { $fail.Add("on branch '$branch', not main") }
$dirty = git status --porcelain
if ($dirty) { $fail.Add("working tree not clean:`n" + ($dirty -join "`n")) }
git fetch -q origin
$ahead = (git rev-list --count origin/main..HEAD).Trim()
$behind = (git rev-list --count HEAD..origin/main).Trim()
if ($behind -ne '0') { $fail.Add("main is $behind commit(s) behind origin/main - pull first") }

# 2. version constant
$vlaBas = Get-Content (Join-Path $root 'src\VLA.bas')
$constLine = $vlaBas | Where-Object { $_ -match 'Public Const VLA_RELEASE_VERSION As String = "([^"]+)"' } | Select-Object -First 1
$inSource = if ($constLine -match '"([^"]+)"') { $Matches[1] } else { '' }
if ($inSource -ne $Version) { $fail.Add("VLA_RELEASE_VERSION in src/VLA.bas is '$inSource', not '$Version' - bump it, rebuild, retest") }

# 3. tag not taken
if (git tag -l $tag) { $fail.Add("tag $tag already exists locally") }
if (git ls-remote --tags origin $tag) { $fail.Add("tag $tag already exists on origin") }

# 4. release notes section
$notesPath = Join-Path $root 'docs\RELEASES.md'
$notes = @()
if (Test-Path $notesPath) {
    $lines = Get-Content $notesPath
    $start = -1
    for ($i = 0; $i -lt $lines.Count; $i++) { if ($lines[$i] -match ('^## ' + [regex]::Escape($Version) + '(\s|$)')) { $start = $i; break } }
    if ($start -lt 0) { $fail.Add("docs/RELEASES.md has no '## $Version' section - write the notes first") }
    else {
        $end = $lines.Count
        for ($j = $start + 1; $j -lt $lines.Count; $j++) { if ($lines[$j] -match '^## ') { $end = $j; break } }
        $notes = $lines[($start + 1)..($end - 1)]
        $body = ($notes -join "`n").Trim()
        # The placeholder RELEASES.md keeps for the next version ("*(next: write
        # this before running the release)*") is longer than the emptiness
        # floor, so it is refused by name - otherwise it would publish as the
        # release's own notes.
        if ($body.Length -lt 40 -or $body -match '\(next:') { $fail.Add("the '## $Version' section in docs/RELEASES.md is empty or still the placeholder - write the notes first") }
    }
} else { $fail.Add('docs/RELEASES.md missing') }

# 5. static ratchets. A check that writes to stderr (Write-Error) must not
# become a terminating error here - PowerShell 5.1 wraps native stderr in
# ErrorRecords - so the preference is relaxed for the call and the verdict
# is the exit code alone.
$prevEap = $ErrorActionPreference
$ErrorActionPreference = 'Continue'
foreach ($chk in Get-ChildItem (Join-Path $root 'tools') -Filter 'check_*.ps1' | Sort-Object Name) {
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File $chk.FullName 2>&1 | ForEach-Object { "$_" }
    $code = $LASTEXITCODE
    if ($code -ne 0) { $fail.Add("$($chk.Name) failed (exit $code):`n" + (($out | Select-Object -Last 8) -join "`n")) }
    else { Write-Host ("  ok  " + $chk.Name) }
}
$ErrorActionPreference = $prevEap

# 10. the spellings kept (SD-4; see the header). The script that asks writes
# to standard output alone, so nothing here is redirected. Its last line is
# its verdict; where it fails, all it printed is kept, since the rows that
# name a sentence with both of its readings stand under the first book that
# gave them and not at the end, and it prints twelve of a book's at most.
$spellings = Join-Path $root 'tools\spellings_kept.ps1'
$said = @(& powershell -NoProfile -ExecutionPolicy Bypass -File $spellings)
$code = $LASTEXITCODE
if ($code -ne 0) {
    $fail.Add("tools\spellings_kept.ps1 exited $code - a sentence the last release read is read differently or refused now, or it could not be asked (SD-4):`n" + ($said -join "`n"))
} else { Write-Host ("  ok  spellings_kept.ps1 - " + ($said | Select-Object -Last 1)) }

# 6. build artifacts present and fresh
$assets = @('Frazaro_English.xlam', 'Frazaro_Espanol.xlam') | ForEach-Object { Join-Path $root $_ }
$newestSource = Get-ChildItem (Join-Path $root 'src'), (Join-Path $root 'scripts') -Recurse -File | Sort-Object LastWriteTime -Descending | Select-Object -First 1
foreach ($a in $assets) {
    if (-not (Test-Path $a)) { $fail.Add("missing build artifact: $a (run VlaBuildAddin)"); continue }
    $age = Get-Item $a
    if ($newestSource -and $age.LastWriteTime -lt $newestSource.LastWriteTime) {
        $fail.Add("$($age.Name) ($($age.LastWriteTime)) is older than $($newestSource.FullName) ($($newestSource.LastWriteTime)) - rebuild")
    }
}

# 9. the installer - a CHECK, not an attestation (see the header). Every
# failure names installer\build_installer.ps1, the one command that fixes it.
$installer   = Join-Path $root 'installer\output\FrazaroSetup.exe'
$versionIss  = Join-Path $root 'installer\version.iss'
$englishXlam = Join-Path $root 'Frazaro_English.xlam'
if (-not (Test-Path $installer)) {
    $fail.Add("missing installer: $installer - run installer\build_installer.ps1 (after VlaBuildAddin, lock, and sign)")
} else {
    $exe = Get-Item $installer
    if ((Test-Path $englishXlam) -and $exe.LastWriteTime -lt (Get-Item $englishXlam).LastWriteTime) {
        $fail.Add("FrazaroSetup.exe ($($exe.LastWriteTime)) is older than Frazaro_English.xlam ($((Get-Item $englishXlam).LastWriteTime)) - it embeds that file; rerun installer\build_installer.ps1")
    }
    $issVer = ''
    if (Test-Path $versionIss) {
        $m = [regex]::Match((Get-Content $versionIss -Raw), '#define MyAppVersion "([^"]+)"')
        if ($m.Success) { $issVer = $m.Groups[1].Value }
    }
    if ($issVer -ne $Version) {
        $fail.Add("installer\version.iss declares '$issVer', not '$Version' - VlaBuildAddin writes it; rebuild the add-in, then rerun installer\build_installer.ps1")
    }
    # The signature, read back from the file and held to installer\signer.psd1
    # by the script that signed it. That script writes to standard output
    # alone, so nothing here is redirected.
    $signScript = Join-Path $root 'installer\sign_installer.ps1'
    $said = @(& powershell -NoProfile -ExecutionPolicy Bypass -File $signScript -Path $installer -Check)
    if ($LASTEXITCODE -ne 0) {
        $fail.Add("the installer is not signed as installer\signer.psd1 expects - " + (($said -join ' ') -replace '^NOT [A-Z ]+ - ', '') + " Rerun installer\build_installer.ps1")
    }
    # The uninstaller inside it: the two lines of Frazaro.iss that make Inno
    # Setup sign it at every compile.
    $issText = Get-Content (Join-Path $root 'installer\Frazaro.iss') -Raw
    if ($issText -notmatch '(?m)^SignTool=\S' -or $issText -notmatch '(?m)^SignedUninstaller=yes\s*$') {
        $fail.Add("installer\Frazaro.iss no longer names a sign tool and asks for a signed uninstaller (SignTool=..., SignedUninstaller=yes) - the uninstaller would ship unsigned")
    }
}
$assets += $installer

# 7. the lock attestation
if (-not $Locked) { $fail.Add('pass -Locked once both .xlam VBA projects are locked in the VBE (DEPLOY.md, Building the add-in, step 4); VBA has no API to verify this, so the switch is the record') }

# 8. the signing attestation. Separate from -Locked on purpose - see the
# header. Both are per-EDITION: signing only Frazaro_English.xlam and
# shipping Frazaro_Espanol.xlam unsigned is the exact failure the stale
# singular "the built Frazaro.xlam" wording in DEPLOY.md used to invite.
if (-not $Signed) { $fail.Add('pass -Signed once both .xlam VBA projects are signed in the VBE (DEPLOY.md, Building the add-in, step 5) - Tools > Digital Signature, once per edition; VBA has no API to verify this, so the switch is the record') }

if ($fail.Count -gt 0) {
    Write-Host "NOT RELEASED - $($fail.Count) problem(s):"
    $fail | ForEach-Object { Write-Host "  - $_" }
    exit 1
}

Write-Host "Preflight clean for $tag ($ahead local commit(s) to push)."
$notesFile = Join-Path $env:TEMP "frazaro-release-notes-$Version.md"
Set-Content -Path $notesFile -Value ($notes -join "`n") -Encoding UTF8

if ($DryRun) {
    Write-Host "DRY RUN - would: git push origin main; git tag -a $tag; git push origin $tag; gh release create $tag $(($assets | ForEach-Object { Split-Path $_ -Leaf }) -join ' ') --notes-file $notesFile"
    exit 0
}

git push origin main
git tag -a $tag -m "Frazaro $Version"
git push origin $tag
& gh release create $tag @assets --repo $Repo --title "Frazaro $Version" --notes-file $notesFile
if ($LASTEXITCODE -ne 0) { Write-Host 'gh release create failed - tag and main are pushed; re-run gh release create by hand'; exit 1 }
Write-Host "Released ${tag}: https://github.com/$Repo/releases/tag/$tag"
exit 0
