<#
sign_installer.ps1 - sign one of the installer's files as installer\signer.psd1
says, or check one against it.

Inno Setup runs it. installer\build_installer.ps1 hands ISCC this script as
its sign tool, and ISCC calls it for each file it signs: the uninstaller,
then FrazaroSetup.exe. Until DI.7 (2026-12-18) it was run once, after ISCC,
on FrazaroSetup.exe alone, and the uninstaller that installer writes onto a
person's disk (unins000.exe) carried no signature: a file signed after the
build cannot reach what is packed inside it.

It makes no certificate. Until DI.7, when its certificate was missing it
made a new one of the same name, with a key that could be exported, and
said so in one line, so that a build could go out under a key nobody had
chosen. The certificate signer.psd1 names is there, or nothing is signed.

Why the installer and not the add-in: Office's package format has no
Authenticode Subject Interface Package on Windows, so nothing signs an
.xlam this way ("The form specified for the subject is not one supported or
known by the specified trust provider"; DEPLOY.md, "Code signing"). The
add-in's VBA project is signed in the VBE, with a certificate of its own.

Usage:
  powershell -File installer\sign_installer.ps1                       say what signer.psd1 asks
  powershell -File installer\sign_installer.ps1 -Path <file>          sign the file, then check it
  powershell -File installer\sign_installer.ps1 -Path <file> -Check   check it, and sign nothing
  -SignerFile <file> reads another signer file, to try a certificate before
  signer.psd1 names it.
Exit code: 0 done, and the file shows what the signer file expects; 1 with
the reason in words. It writes to standard output alone, and to -Log when
one is given: in a quiet compile ISCC shows a sign tool's exit code and
none of its words.
#>
param(
    [string]$Path = '',
    [switch]$Check,
    [string]$SignerFile = "$PSScriptRoot\signer.psd1",
    [string]$Log = ''
)
$ErrorActionPreference = 'Stop'
$signerName = Split-Path -Leaf $SignerFile

function Say([string]$line) {
    Write-Host $line
    if ($Log) {
        # A log that cannot be written must not stop a signing.
        $stamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        try { Add-Content -LiteralPath $Log -Value "$stamp  $line" -Encoding UTF8 } catch { }
    }
}

function Stop-With([string]$verdict, [string]$why) {
    Say "$verdict - $why"
    exit 1
}

# The signer file as a table, or the sentence that says what is wrong with
# it. The file is data: Import-PowerShellDataFile runs nothing it holds.
function Read-Signer([string]$file) {
    if (-not (Test-Path -LiteralPath $file)) { return "there is no signer file at $file" }
    try { $s = Import-PowerShellDataFile -LiteralPath $file }
    catch { return "$signerName does not read as a PowerShell data file: $($_.Exception.Message)" }

    $texts = @('Certificate', 'TimestampServer', 'Subject', 'Thumbprint')
    $flags = @('Trusted', 'Timestamped')
    foreach ($key in $s.Keys) {
        if (($texts + $flags) -notcontains $key) { return "$signerName has a line this script does not know, '$key'" }
    }
    foreach ($key in $texts) {
        if (-not $s.ContainsKey($key)) { return "$signerName has no '$key' line" }
        if ($s[$key] -isnot [string]) { return "${signerName}: '$key' must be a text in quotes" }
    }
    foreach ($key in $flags) {
        if (-not $s.ContainsKey($key)) { return "$signerName has no '$key' line" }
        if ($s[$key] -isnot [bool]) { return "${signerName}: '$key' must be `$true or `$false" }
    }

    $s.Thumbprint = ($s.Thumbprint -replace '\s', '').ToUpperInvariant()
    if ($s.Certificate.Trim() -eq '') { return "$signerName names no certificate to sign with ('Certificate' is empty)" }
    if ($s.Subject.Trim() -eq '') { return "$signerName expects no signer ('Subject' is empty)" }
    if ($s.Thumbprint -ne '' -and $s.Thumbprint -notmatch '^[0-9A-F]{40}$') {
        return "${signerName}: 'Thumbprint' is not a certificate's thumbprint, which is 40 characters of 0 to 9 and A to F"
    }
    if ($s.Thumbprint -eq '' -and -not $s.Trusted) {
        return "$signerName expects a subject and nothing more, and any certificate made with that name carries it: give 'Thumbprint', or set 'Trusted' to `$true"
    }
    if ($s.Timestamped -and $s.TimestampServer.Trim() -eq '') {
        return "$signerName expects a time stamp and names no server to ask ('TimestampServer' is empty)"
    }
    return $s
}

# The newest signtool.exe of the Windows SDKs on this PC, else the one on
# the PATH, else ''.
function Find-SignTool {
    $kits = ${env:ProgramFiles(x86)}
    if ($kits) {
        $bin = Join-Path $kits 'Windows Kits\10\bin'
        if (Test-Path $bin) {
            $newest = Get-ChildItem -Path $bin -Directory |
                Where-Object { $_.Name -match '^\d+\.\d+\.\d+\.\d+$' -and (Test-Path (Join-Path $_.FullName 'x64\signtool.exe')) } |
                Sort-Object { [version]$_.Name } -Descending | Select-Object -First 1
            if ($newest) { return (Join-Path $newest.FullName 'x64\signtool.exe') }
        }
    }
    $onPath = Get-Command signtool.exe -ErrorAction SilentlyContinue
    if ($onPath) { return $onPath.Source }
    return ''
}

# A program run to its end, its two streams read as one text. Windows
# PowerShell 5.1 turns a program's error stream into errors of its own when
# the stream is redirected in the language, so the process is started here.
function Invoke-Program([string]$exe, [string]$arguments) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $exe
    $psi.Arguments = $arguments
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    $p = [System.Diagnostics.Process]::Start($psi)
    $errors = $p.StandardError.ReadToEndAsync()
    $output = $p.StandardOutput.ReadToEnd()
    $p.WaitForExit()
    $text = ($output + "`n" + $errors.Result).Trim()
    return @{ Code = $p.ExitCode; Text = $text }
}

# What Windows reads of a file's signature.
function Read-Signature([string]$file) {
    $sig = Get-AuthenticodeSignature -LiteralPath $file
    $cert = $sig.SignerCertificate
    return @{
        Status      = "$($sig.Status)"
        Subject     = if ($cert) { $cert.Subject } else { '' }
        Thumbprint  = if ($cert) { $cert.Thumbprint } else { '' }
        Timestamped = [bool]$sig.TimeStamperCertificate
    }
}

function Format-Signature($shown) {
    $stamp = if ($shown.Timestamped) { 'time stamped' } else { 'no time stamp' }
    return "signed by '$($shown.Subject)', thumbprint $($shown.Thumbprint), status $($shown.Status), $stamp"
}

# Where a file's signature is not what the signer file expects, in
# sentences; none when it is.
function Get-Faults($signer, $shown) {
    $faults = @()
    if ($shown.Status -eq 'NotSigned') { return @('it carries no signature') }
    if ($shown.Status -eq 'HashMismatch') { return @('it was changed after it was signed') }
    if (@('Valid', 'UnknownError', 'NotTrusted') -notcontains $shown.Status) {
        return @("Windows reads no signature from it (status $($shown.Status))")
    }
    if ($shown.Subject -ne $signer.Subject) {
        $faults += "its signer is '$($shown.Subject)', where '$($signer.Subject)' is expected"
    }
    if ($signer.Thumbprint -ne '' -and $shown.Thumbprint -ne $signer.Thumbprint) {
        $faults += "its certificate's thumbprint is $($shown.Thumbprint), where $($signer.Thumbprint) is expected"
    }
    if ($signer.Trusted -and $shown.Status -ne 'Valid') {
        $faults += "Windows does not follow its certificate to a root it trusts (status $($shown.Status), where Valid is expected)"
    }
    if ($signer.Timestamped -and -not $shown.Timestamped) {
        $faults += 'it carries no time stamp, where one is expected'
    }
    return $faults
}

$signer = Read-Signer $SignerFile
if ($signer -is [string]) { Stop-With 'NOT SIGNED' $signer }

if ($Path -eq '') {
    $stampAsked = if ($signer.TimestampServer.Trim() -ne '') { "a time stamp from $($signer.TimestampServer.Trim())" } else { 'no time stamp' }
    $pinned = if ($signer.Thumbprint -ne '') { ", thumbprint $($signer.Thumbprint)" } else { '' }
    $trust = if ($signer.Trusted) { 'trusted by Windows' } else { 'trusted by Windows or not' }
    $stampExpected = if ($signer.Timestamped) { 'time stamped' } else { 'time stamped or not' }
    Say "$SignerFile asks for:"
    Say "  signing with $($signer.Certificate.Trim()), and $stampAsked"
    Say "  a signed file to show '$($signer.Subject)'$pinned, $trust, $stampExpected"
    exit 0
}

if (-not (Test-Path -LiteralPath $Path)) { Stop-With 'NOT SIGNED' "there is no file at $Path" }
$fileName = Split-Path -Leaf $Path

if (-not $Check) {
    $signtool = Find-SignTool
    if ($signtool -eq '') {
        Stop-With 'NOT SIGNED' "signtool.exe is in no Windows SDK under Program Files (x86)\Windows Kits\10\bin and not on the PATH - install the Windows SDK's signing tools"
    }
    $arguments = 'sign /fd SHA256 ' + $signer.Certificate.Trim()
    if ($signer.TimestampServer.Trim() -ne '') { $arguments += ' /tr "' + $signer.TimestampServer.Trim() + '" /td SHA256' }
    $arguments += ' "' + $Path + '"'
    $ran = Invoke-Program $signtool $arguments
    if ($ran.Code -ne 0) {
        # signtool ends some lines with two carriage returns; a stray one
        # would break the log's line in two for whoever reads it back.
        $words = ($ran.Text -split '[\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }) -join ' | '
        Stop-With 'NOT SIGNED' "signtool ended with code $($ran.Code) on $fileName, saying: $words || This script makes no certificate: what $signerName names must be in reach, the certificate in this account's store, on its token or at its service, and the time stamp server if it names one."
    }
}

$shown = Read-Signature $Path
$faults = @(Get-Faults $signer $shown)
if ($faults.Count -gt 0) {
    Stop-With 'NOT AS EXPECTED' ("${fileName}: " + ($faults -join '; ') + ". $signerName says what is expected.")
}
$verdict = if ($Check) { 'AS EXPECTED' } else { 'SIGNED' }
Say "${verdict}: $Path"
Say ('  ' + (Format-Signature $shown))
exit 0
