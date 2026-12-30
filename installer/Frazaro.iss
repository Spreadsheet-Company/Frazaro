; DI.2 -- per-user installer for Frazaro. Copies the built add-in plus
; its two required companion files (prelude.vla, english.vla) under
; %AppData%\Frazaro -- no admin rights needed (PrivilegesRequired=lowest)
; -- and registers a real Windows uninstall entry that removes what this
; installer placed and, since SEC.33, what the add-in kept for the person:
; its entries in Excel's lists of add-ins in whatever form Excel wrote
; them, the approvals given to phrasebooks, and the console's history in
; the same folder. The uninstall asks for Excel to be closed first
; ([Code], CurUninstallStepChanged). It deletes no file it does not name:
; a file a person put in the folder stays, and the folder with it
; ([UninstallDelete]), and the uninstall's last box then says which files
; it left and where (closing.iss, included below).
;
; Also auto-registers the add-in with Excel via the OPEN/OPENn
; mechanism under HKCU\...\Excel\Options -- the same registry entry the
; Add-Ins dialog itself writes when you tick a box, so no separate
; "Browse to Frazaro.xlam and check it" step is needed. Live-verified
; on this machine (not assumed from documentation): wrote a throwaway
; OPEN value pointing at a real, minimal test .xlam, launched a fresh
; Excel via COM automation, and confirmed Application.AddIns lists it
; with Installed=True (matching the built-in add-ins that are NOT
; ticked, which read Installed=False) -- then confirmed OPEN1 (a
; second, numbered slot) works identically and that Excel deduplicates
; by path rather than double-loading. Cleaned up afterwards; no
; standing state was left from that test. What reads and writes those
; values is autoload.iss, included below, held to scripts\autoload.txt by
; autoload_test.iss (tools\check_autoload_twin.ps1 -Run).
;
; Deliberately does NOT touch the Trust Center macro-security setting
; (needed only for Compile, never for Interpret) -- that one setting is
; specifically walled off by Microsoft from installer automation for
; individual users, on purpose (it's the setting a malicious installer
; would most want to flip silently), so no installer can script around
; it. It stays the one honest manual step (POST_INSTALL.txt, shown on
; the wizard's finish page) -- same doctrine DEPLOY.md already applies
; to locking the VBA project.
;
; Build with: powershell -File installer\build_installer.ps1, which
; hands ISCC the sign tool that [Setup] names below (DI.7). A bare
; "ISCC.exe installer\Frazaro.iss", or Compile in the Inno Setup IDE,
; stops at that line ("Value of [Setup] section directive SignTool is
; invalid") unless a sign tool of that name is set up there, so no
; build of this script comes out unsigned. Requires
; Frazaro_English.xlam AND version.iss to already exist (run
; VlaBuildAddin first - it writes both) and scripts\prelude.vla /
; scripts\polyglotta\english.vla to exist (they ship in the repo
; already).
; Output: installer\output\FrazaroSetup.exe, signed as
; installer\signer.psd1 says, and so is the uninstaller packed inside
; it (see DEPLOY.md's "Code signing" section for why the .xlam itself
; isn't signed this way).

#define MyAppName "Frazaro"
; DI.3a: MyAppVersion now comes from version.iss (VLA_Build.bas's
; VlaWriteInstallerVersion, generated from VLA.VLA_RELEASE_VERSION on
; every build) instead of a literal here - the literal sat at "1.0",
; untouched, for this installer's entire life, because nothing forced a
; human to remember two places. Run VlaBuildAddin at least once before
; building this installer, or version.iss will not exist yet.
#include "version.iss"
; DI.7: the legal name, letter for letter as the certificate and the
; Microsoft Store's listing give it. Windows shows it as the publisher
; under Installed apps. It read "Frazaro", the product's name.
#define MyAppPublisher "Spreadsheet Company LLC"

[Setup]
AppId={{7329BF19-5722-4CE6-B885-E6B61B6615C7}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={userappdata}\Frazaro
DisableProgramGroupPage=yes
DisableDirPage=yes
PrivilegesRequired=lowest
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=output
OutputBaseFilename=FrazaroSetup
Compression=lzma
SolidCompression=yes
WizardStyle=modern
InfoAfterFile=POST_INSTALL.txt
UninstallDisplayName={#MyAppName}
; DI.7: Inno Setup signs the uninstaller only when a sign tool is set
; ("yes if a SignTool is set, no otherwise"), and a signature put on
; FrazaroSetup.exe after the build cannot reach the unins000.exe packed
; inside it, which went onto a person's disk unsigned. The tool is
; installer\sign_installer.ps1, which build_installer.ps1 names to ISCC
; (/Sfrazarosign=...); with one set, ISCC has the uninstaller signed at
; every compile and keeps no signed copy from the last. SignedUninstaller
; is written out so that taking the tool away stops the compile and
; cannot quietly ship the uninstaller unsigned again.
SignTool=frazarosign
SignedUninstaller=yes
; SEC.33, the narrower delete: Setup writes what an uninstall is to remove
; into a record beside the uninstaller (unins000.dat), and by default an
; install over an older one adds to the older record. Every Setup before
; this one recorded "delete {app} with everything in it" ([UninstallDelete],
; below), so an upgrade that added to that record would still delete the
; folder whole. Each install therefore writes the record anew. Nothing an
; older Setup installed goes unrecorded by that: every Setup since the
; first has installed the same three files to the same three places
; ([Files]). A file that a later Setup stops installing is named under
; [InstallDelete] from then on, since no record will remember it.
UninstallLogMode=overwrite

[Files]
; EDITIONMANIFEST.2/3: the build's own output renamed Frazaro.xlam ->
; Frazaro_English.xlam (this installer stays English-only, per DEPLOY.md
; - EDITION-ESPANOL's own job to give it a per-edition pass), and
; english.vla moved into scripts\polyglotta\ (owner, "keep language
; files together") - the installed DestDir stays flat scripts\ either
; way, unrelated to this repo's own source-tree organization.
Source: "..\Frazaro_English.xlam"; DestDir: "{app}"; DestName: "Frazaro.xlam"; Flags: ignoreversion
Source: "..\scripts\prelude.vla"; DestDir: "{app}\scripts"; Flags: ignoreversion
Source: "..\scripts\polyglotta\english.vla"; DestDir: "{app}\scripts"; Flags: ignoreversion

[UninstallDelete]
; SEC.33, the narrower delete. The uninstaller removes what Setup
; installed, by its own record. Beyond that it is given two files by
; their names and three folders to remove only when nothing is left in
; them. The files: the console's history, which the add-in itself writes
; into the person's folder (VLA_Console: %APPDATA%\Frazaro\history.txt,
; wherever the add-in was installed); and Excel's lock file for the
; add-in, hidden beside it, which Excel leaves behind where it ended
; without closing the add-in. The uninstall runs only while Excel is
; closed, so a lock file found then is a stale one. The folders: one that
; stood before the install is in no record of Setup's, so each is named.
; Until this the one line here was "Type: filesandordirs; Name: {app}",
; which deleted the folder with everything in it: a phrasebook a person
; had put beside the add-in, and, for a Setup started with /DIR= at a
; folder of the person's own, that folder's files. No line here deletes a
; folder with what it holds, or a file by a pattern
; (tools\check_autoload_twin.ps1 holds both).
Type: files; Name: "{userappdata}\Frazaro\history.txt"
Type: files; Name: "{app}\~$Frazaro.xlam"
Type: dirifempty; Name: "{app}\scripts"
Type: dirifempty; Name: "{app}"
Type: dirifempty; Name: "{userappdata}\Frazaro"

[Code]
// SEC.33: Excel's list of the add-ins it loads, read and written by one
// rule. Until then the code here compared each OPEN value with the
// add-in's path exactly, which an entry Excel had written again in its
// own form (in quotes, behind /R) never met: an upgrade wrote a second
// entry, and an uninstall took the file and left the entry behind.
#include "autoload.iss"

// SEC.33, the closing line: what of a person's own an uninstall left in
// Frazaro's folder, said once as it ends. It reads names and changes
// nothing.
#include "closing.iss"

// The add-in as Excel's list names it, and Excel's own folder of add-ins,
// where Excel writes an entry as a file name alone.
function FrazaroAddin(): String;
begin
  Result := ExpandConstant('{app}\Frazaro.xlam');
end;

function ExcelAddinsFolder(): String;
begin
  Result := ExpandConstant('{userappdata}\Microsoft\AddIns');
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  Ops: TAutoLoadOps;
begin
  if CurStep = ssPostInstall then
  begin
    // The add-in's path into the first free place of every Office
    // version, or nothing where an entry names it already.
    SetArrayLength(Ops, 0);
    AutoLoadRegisterOps(FrazaroAddin(), ExcelAddinsFolder(), Ops);
    AutoLoadRun(Ops);
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  Ops: TAutoLoadOps;
begin
  if CurUninstallStep = usAppMutexCheck then
  begin
    // SEC.33: not while Excel runs. Excel writes its list of add-ins as
    // it closes, so an entry taken out under a running Excel can come
    // back, naming a file this uninstall has removed. The step comes
    // after the person has said yes to uninstalling and before anything
    // is removed; Abort here leaves everything as it was, and a silent
    // uninstall that suppresses messages ends so without asking.
    if not AutoLoadExcelClosed() then Abort;
  end
  else if CurUninstallStep = usUninstall then
  begin
    // Out of Excel's lists in every Office version, the later entries
    // moved down; then what the add-in kept for the person in the
    // registry and in the temporary folder. Its history file is
    // [UninstallDelete]'s, by name.
    SetArrayLength(Ops, 0);
    AutoLoadUninstallOps(FrazaroAddin(), ExcelAddinsFolder(), GetEnv('TEMP'), Ops);
    AutoLoadRun(Ops);
  end
  else if CurUninstallStep = usDone then
  begin
    // The uninstall is over and Setup has said its own last words, which
    // are the same whether the folder went or stayed. Where files of the
    // person's own are still in it, this says which and where; where none
    // are, it says nothing.
    ClosingSay(ExpandConstant('{app}'), ExpandConstant('{userappdata}\Frazaro'));
  end;
end;
