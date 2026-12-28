<#
build_installer.ps1 - build and sign FrazaroSetup.exe: one command, verified.

Added 2026-09-08 after 0.5.0, 0.5.1 and 0.5.2 all shipped the two .xlam
add-ins and no installer. Nothing was broken; nothing was even wrong. The
installer simply was not named anywhere a release had to pass through:
DEPLOY.md's day-end sequence did not list it, and tools/release.ps1 did not
know it existed, so it could not miss it. This script is now the "build and
sign the installer" step of that sequence, and release.ps1's check 9 refuses
to publish unless this script's output is present, fresh, versioned, and
signed. A step that a script refuses without cannot be forgotten.

What it does, in order, refusing by name at the first failure:
  1. Frazaro_English.xlam exists beside the repository root and is newer
     than every file under src/ and scripts/ - release.ps1's own freshness
     rule, applied here because the installer EMBEDS that file (Frazaro.iss,
     [Files]) and so can never legitimately be fresher than it.
  2. installer\version.iss exists and declares the same version as
     VLA_RELEASE_VERSION in src/VLA.bas. VlaBuildAddin writes version.iss
     (DI.3a); a mismatch means the constant was bumped and the add-in was
     not rebuilt afterwards - the exact slip that would ship an installer
     whose Windows DisplayVersion lies.
  3. ISCC.exe (Inno Setup 6) is where DEPLOY.md documents it, or -IsccPath;
     and installer\signer.psd1 reads: the one file that says which
     certificate signs and what a signed file must show (DI.7).
  4. The installer's reading of Excel's list of add-ins passes its cases
     (SEC.33): tools\check_autoload_twin.ps1 -Run compiles
     installer\autoload_test.iss, a Setup that installs nothing, and runs
     the installer's own rule over scripts\autoload.txt. Pascal Script runs
     nowhere but inside a compiled Setup, so this is the one place the
     installer's copy of the rule is run before it ships.
  5. Runs ISCC over installer\Frazaro.iss -> installer\output\FrazaroSetup.exe,
     handing it installer\sign_installer.ps1 as the sign tool Frazaro.iss
     names. ISCC runs that script for the uninstaller and then for
     FrazaroSetup.exe. Until DI.7 the script was run from here, after ISCC,
     on FrazaroSetup.exe alone, and the uninstaller shipped unsigned.
  6. Verifies the result: the .exe exists and is newer than the add-in it
     embeds; this build's signing log shows that ISCC had the uninstaller
     signed as well as the .exe; and the .exe's signature, read back from
     the file, is what signer.psd1 expects. Unlike the VBA project's lock
     and signature, an .exe signature IS readable
     (Get-AuthenticodeSignature), so this is a check, not an attestation.
     The uninstaller cannot be read back out of the .exe: what stands for
     it is the sign script's own check of it at the moment it was signed,
     which the log records, and a test install (DEPLOY.md).

Host-independent: no Excel, no COM. No network while signer.psd1 names no
time stamp server; with one, which a certificate Windows trusts needs,
signtool asks it once for each file signed. Safe to run repeatedly.
installer\output\ is a build product and is never committed.

Usage:  powershell -File installer\build_installer.ps1 [-IsccPath <path>] [-SignerFile <file>]
        -SignerFile reads another signer file, to try a certificate before
        signer.psd1 names it; release.ps1 checks by signer.psd1 alone.
Exit code: 0 built and signed; 1 with the first failing precondition named.
#>
param(
    [string]$IsccPath = "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe",
    [string]$SignerFile = "$PSScriptRoot\signer.psd1"
)
$ErrorActionPreference = 'Stop'
$root       = Split-Path -Parent $PSScriptRoot
$xlam       = Join-Path $root 'Frazaro_English.xlam'
$iss        = Join-Path $PSScriptRoot 'Frazaro.iss'
$versionIss = Join-Path $PSScriptRoot 'version.iss'
$outDir     = Join-Path $PSScriptRoot 'output'
$exe        = Join-Path $outDir 'FrazaroSetup.exe'
$signScript = Join-Path $PSScriptRoot 'sign_installer.ps1'
$signLog    = Join-Path $outDir 'signing.log'
# The sign tool's name, as the SignTool line of Frazaro.iss gives it.
$signTool   = 'frazarosign'

function Fail([string]$msg) { Write-Host "NOT BUILT - $msg"; exit 1 }

# The sign script run as a program of its own: its lines come back, and its
# exit code is in $LASTEXITCODE.
function Invoke-SignScript([string[]]$arguments) {
    & powershell -NoProfile -ExecutionPolicy Bypass -File $signScript @arguments
}

# 1. the add-in the installer embeds: present and fresh
if (-not (Test-Path $xlam)) { Fail "Frazaro_English.xlam not found beside the repository root - run VlaBuildAddin first" }
$xlamItem = Get-Item $xlam
$newest = Get-ChildItem (Join-Path $root 'src'), (Join-Path $root 'scripts') -Recurse -File |
          Sort-Object LastWriteTime -Descending | Select-Object -First 1
if ($newest -and $xlamItem.LastWriteTime -lt $newest.LastWriteTime) {
    Fail "Frazaro_English.xlam ($($xlamItem.LastWriteTime)) is older than $($newest.FullName) ($($newest.LastWriteTime)) - rebuild the add-in before the installer"
}

# 2. version.iss agrees with the source constant
$constLine = Get-Content (Join-Path $root 'src\VLA.bas') |
             Where-Object { $_ -match 'Public Const VLA_RELEASE_VERSION As String = "([^"]+)"' } | Select-Object -First 1
$srcVer = if ($constLine -match '"([^"]+)"') { $Matches[1] } else { '' }
if (-not (Test-Path $versionIss)) { Fail "installer\version.iss is missing - VlaBuildAddin writes it (DI.3a); run the build" }
$m = [regex]::Match((Get-Content $versionIss -Raw), '#define MyAppVersion "([^"]+)"')
$issVer = if ($m.Success) { $m.Groups[1].Value } else { '' }
if ($issVer -ne $srcVer) {
    Fail "installer\version.iss declares '$issVer' but src/VLA.bas says '$srcVer' - the add-in was not rebuilt after the bump; run VlaBuildAddin, then this script"
}

# 3. the compiler, and the signer file
if (-not (Test-Path $IsccPath)) { Fail "ISCC.exe not found at $IsccPath - install Inno Setup 6, or pass -IsccPath" }
$asked = @(Invoke-SignScript @('-SignerFile', $SignerFile))
if ($LASTEXITCODE -ne 0) { Fail (($asked -join ' ') -replace '^NOT SIGNED - ', '') }
$asked | ForEach-Object { Write-Host $_ }

# 4. the installer's rule against its cases, compiled and run
$twinCheck = Join-Path $root 'tools\check_autoload_twin.ps1'
$twinSaid = @(& powershell -NoProfile -ExecutionPolicy Bypass -File $twinCheck '-Run' '-IsccPath' $IsccPath)
if ($LASTEXITCODE -ne 0) { Fail ("the installer's reading of Excel's list of add-ins did not pass its cases (tools\check_autoload_twin.ps1 -Run): " + ($twinSaid -join ' ')) }
$twinSaid | ForEach-Object { Write-Host $_ }

# 5. build. ISCC runs the sign script for each file it signs. In a sign
# tool's command $q stands for a quote and $f for the file, so a $ of a
# path's own is written twice.
function Quoted([string]$path) { '$q' + $path.Replace('$', '$$') + '$q' }
New-Item -ItemType Directory -Force $outDir | Out-Null
if (Test-Path -LiteralPath $signLog) { Remove-Item -LiteralPath $signLog -Force }
$signCommand = 'powershell.exe -NoProfile -ExecutionPolicy Bypass -File ' + (Quoted $signScript) +
               ' -SignerFile ' + (Quoted $SignerFile) + ' -Log ' + (Quoted $signLog) + ' -Path $f'
Write-Host "Building FrazaroSetup.exe $issVer from $iss ..."
& $IsccPath /Q "/S$signTool=$signCommand" $iss
if ($LASTEXITCODE -ne 0) {
    # A quiet compile gives a sign tool's exit code and none of its words.
    $code = $LASTEXITCODE
    $refusal = ''
    if (Test-Path -LiteralPath $signLog) {
        $said = @(Get-Content -LiteralPath $signLog | Where-Object { $_ -match 'NOT SIGNED - |NOT AS EXPECTED - ' })
        if ($said.Count -gt 0) { $refusal = '. The sign script said: ' + ($said[-1] -replace '^\S+ \S+  ', '') }
    }
    Fail "ISCC.exe exited $code$refusal"
}
if (-not (Test-Path $exe)) { Fail "ISCC reported success but $exe is not there - check OutputDir/OutputBaseFilename in Frazaro.iss" }

# 6. verify what was produced, the same way release.ps1 will
$exeItem = Get-Item $exe
if ($exeItem.LastWriteTime -lt $xlamItem.LastWriteTime) { Fail "the built installer is older than the add-in it embeds - clock skew? rebuild" }
$signedNames = @()
if (Test-Path -LiteralPath $signLog) {
    foreach ($line in Get-Content -LiteralPath $signLog) {
        $found = [regex]::Match($line, '  SIGNED: (.+)$')
        if ($found.Success) { $signedNames += (Split-Path -Leaf $found.Groups[1].Value) }
    }
}
if ($signedNames -notcontains 'FrazaroSetup.exe') { Fail "the signing log does not show FrazaroSetup.exe signed in this build ($signLog)" }
$inside = @($signedNames | Where-Object { $_ -ne 'FrazaroSetup.exe' } | Select-Object -Unique)
if ($inside.Count -eq 0) {
    Fail "ISCC did not have the uninstaller signed, so it would ship unsigned - Frazaro.iss must keep SignedUninstaller=yes beside its SignTool line"
}
$checked = @(Invoke-SignScript @('-SignerFile', $SignerFile, '-Path', $exe, '-Check'))
if ($LASTEXITCODE -ne 0) { Fail ($checked -join ' ') }

Write-Host ("BUILT AND SIGNED: {0}" -f $exe)
Write-Host ("  {0:N0} bytes, version {1}" -f $exeItem.Length, $issVer)
$checked | Select-Object -Skip 1 | ForEach-Object { Write-Host $_ }
Write-Host ("  the uninstaller packed inside it was signed in the same build, and checked as it was signed ({0})" -f ($inside -join ', '))
if (($checked -join ' ') -match 'status UnknownError') {
    Write-Host "  status UnknownError is what Windows says of a certificate this PC issued to itself; one that Windows trusts reads Valid (DEPLOY.md, Code signing)"
}
exit 0
