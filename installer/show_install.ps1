<#
show_install.ps1 - what Frazaro has on this PC, read and printed. It changes
nothing (SEC.33).

For the Windows account that runs it, it prints:
  - Excel's list of the add-ins it loads at its start: the values OPEN,
    OPEN1, ... under HKCU\Software\Microsoft\Office\<version>\Excel\Options,
    each as it stands, so that the form Excel writes an entry in can be read;
  - the add-ins Excel knows and has not ticked: the names of the values
    under ...\Excel\Add-in Manager;
  - whether the phrasebook approvals are there
    (HKCU\Software\VB and VBA Program Settings\Frazaro), and how many;
  - what stands in %APPDATA%\Frazaro, where the installer puts the add-in
    and where the console keeps its history;
  - whether the script of a standalone uninstall is in %TEMP%;
  - Windows' own uninstall entry for Frazaro;
  - whether an Excel is running in this Windows session.

It is the instrument of the uninstall's hand test: run it before and after
an install, an untick, a tick and an uninstall, and compare. Every other
add-in's entry is printed as it stands, since an uninstall must leave those
alone. It reads the registry by itself and shares no line with the rule the
installer and the add-in read Excel's list by (installer\autoload.iss), so
it is a second witness and not the first one asked twice.

With -Label the same lines are also added to a file, under the label and
the time, so that a whole test's readings end up in one place:
target\show_install.txt, or the file -LogPath names.

Usage:  powershell -File installer\show_install.ps1
        powershell -File installer\show_install.ps1 -Label "after the untick"
#>
param(
    [string]$Label = '',
    [string]$LogPath = ''
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$lines = New-Object System.Collections.Generic.List[string]

function Say([string]$text) { $lines.Add($text) }

# ---- Excel's two lists, in every Office version that keeps Excel's options
$office = 'HKCU:\Software\Microsoft\Office'
$versions = @()
if (Test-Path -LiteralPath $office) {
    foreach ($key in @(Get-ChildItem -LiteralPath $office)) {
        if (Test-Path -LiteralPath (Join-Path $key.PSPath 'Excel\Options')) { $versions += $key.PSChildName }
    }
}
if ($versions.Count -eq 0) { Say 'Excel keeps no options for this account: there is no list of add-ins to read.' }

foreach ($version in $versions) {
    $options = Get-Item -LiteralPath (Join-Path $office ($version + '\Excel\Options'))
    $places = @()
    foreach ($name in $options.GetValueNames()) {
        if ($name -match '^OPEN([0-9]*)$') {
            $index = 0
            if ($Matches[1] -ne '') { $index = [int]$Matches[1] }
            $places += New-Object PSObject -Property @{ Index = $index; Name = $name }
        }
    }
    $places = @($places | Sort-Object Index)
    Say ("Excel $version loads at its start (Excel\Options): " + $places.Count + ' entr' + $(if ($places.Count -eq 1) { 'y' } else { 'ies' }))
    $expected = 0
    foreach ($place in $places) {
        if ($place.Index -ne $expected) {
            Say ('    (no value named ' + $(if ($expected -eq 0) { 'OPEN' } else { "OPEN$expected" }) + ': Excel reads no further than a missing name)')
        }
        $kind = $options.GetValueKind($place.Name)
        $value = $options.GetValue($place.Name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
        if ($kind -eq [Microsoft.Win32.RegistryValueKind]::String) {
            Say ('    ' + $place.Name + ' = ' + $value)
        } elseif ($kind -eq [Microsoft.Win32.RegistryValueKind]::ExpandString) {
            Say ('    ' + $place.Name + ' = ' + $value + '    [a text of the expanding kind]')
        } else {
            Say ('    ' + $place.Name + ' is not a text    [' + $kind + ']')
        }
        $expected = $place.Index + 1
    }

    $managerPath = Join-Path $office ($version + '\Excel\Add-in Manager')
    if (Test-Path -LiteralPath $managerPath) {
        $names = @((Get-Item -LiteralPath $managerPath).GetValueNames())
        Say ("Excel $version knows and has not ticked (Excel\Add-in Manager): " + $names.Count + ' entr' + $(if ($names.Count -eq 1) { 'y' } else { 'ies' }))
        foreach ($name in $names) { Say ('    ' + $name) }
    } else {
        Say "Excel $version knows and has not ticked (Excel\Add-in Manager): no such key"
    }
}

# ---- what the add-in keeps for the person
$approvals = 'HKCU:\Software\VB and VBA Program Settings\Frazaro'
if (Test-Path -LiteralPath $approvals) {
    $count = 0
    foreach ($section in @(Get-ChildItem -LiteralPath $approvals)) { $count += $section.ValueCount }
    Say ("Phrasebook approvals (HKCU\Software\VB and VBA Program Settings\Frazaro): there, $count answer" + $(if ($count -eq 1) { '' } else { 's' }))
} else {
    Say 'Phrasebook approvals (HKCU\Software\VB and VBA Program Settings\Frazaro): none, the key is not there'
}

$folder = Join-Path $env:APPDATA 'Frazaro'
if (Test-Path -LiteralPath $folder) {
    $files = @(Get-ChildItem -LiteralPath $folder -Recurse -File -Force)
    Say ('The folder %APPDATA%\Frazaro: there, ' + $files.Count + ' file' + $(if ($files.Count -eq 1) { '' } else { 's' }))
    foreach ($file in $files) { Say ('    ' + $file.FullName.Substring($folder.Length + 1)) }
} else {
    Say 'The folder %APPDATA%\Frazaro: not there'
}

if (Test-Path -LiteralPath (Join-Path $env:TEMP 'VlaSelfDelete.ps1')) {
    Say 'The script %TEMP%\VlaSelfDelete.ps1: there'
} else {
    Say 'The script %TEMP%\VlaSelfDelete.ps1: not there'
}

# ---- Windows' uninstall entry, a per-user one
$uninstall = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall'
$entries = @()
if (Test-Path -LiteralPath $uninstall) {
    foreach ($key in @(Get-ChildItem -LiteralPath $uninstall)) {
        $name = [string]$key.GetValue('DisplayName')
        if ($name -like 'Frazaro*') { $entries += $key }
    }
}
if ($entries.Count -eq 0) {
    Say "Windows' Installed apps: no Frazaro"
} else {
    foreach ($key in $entries) {
        Say ("Windows' Installed apps: " + $key.GetValue('DisplayName') + ' ' + $key.GetValue('DisplayVersion') + ', publisher ' + $key.GetValue('Publisher'))
    }
}

# ---- Excel itself, in this Windows session
$session = (Get-Process -Id $PID).SessionId
$excels = @(Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session })
if ($excels.Count -eq 0) {
    Say 'Excel: not running'
} else {
    Say ('Excel: running (' + $excels.Count + ' process' + $(if ($excels.Count -eq 1) { '' } else { 'es' }) + ')')
}

$lines | ForEach-Object { Write-Output $_ }

if ($Label -ne '') {
    if ($LogPath -eq '') { $LogPath = Join-Path $root 'target\show_install.txt' }
    $logFolder = Split-Path -Parent $LogPath
    if (-not (Test-Path -LiteralPath $logFolder)) { New-Item -ItemType Directory -Path $logFolder | Out-Null }
    $entry = @('', ('=== ' + $Label + '    ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))) + $lines
    Add-Content -LiteralPath $LogPath -Value $entry -Encoding UTF8
    Write-Output ''
    Write-Output ("(added to $LogPath under: $Label)")
}
