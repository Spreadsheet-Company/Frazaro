# Frazaro — security and architecture summary for IT reviewers

*SIG.1 · **Frazaro 0.5.6** · 2026-09-10. For later builds, see
[README.md's open items](../README.md#known-open-security-items).*

## 1. What it is, and the gate you will actually decide on

An Excel add-in (`.xlam`) written in VBA. People write programs as English
sentences in cells. **Interpret** (the default) runs them in place, writing
no code; **Compile** (opt-in) writes them out as VBA modules in the
workbook. Open source; generated code belongs to the user
([OUTPUT-EXCEPTION.md](../OUTPUT-EXCEPTION.md)). A beta from one
maintainer, without warranty.

**It is a macro add-in, so your macro policy decides whether it runs.**

- A downloaded `.xlam` carries Windows' Mark of the Web, and Excel blocks
  it. **For Excel add-ins a digital signature does not lift that block**
  [1]. Remove the mark (Properties → Unblock) or use a Trusted Location
  [1]. Files placed by the installer carry no mark (`DEPLOY.md`, tested).
- The VBA project is signed with a **self-signed** certificate
  (`CN=Frazaro VBA Signing`). `tools/release.ps1` will not publish without
  the maintainer's attestation that it is signed; VBA has no API to verify
  it. Under Microsoft's baseline ("disable all except digitally signed
  macros", "require a trusted publisher") [1], you would deploy that
  certificate as a Trusted Publisher. It is not yet published separately.
  `FrazaroSetup.exe` is Authenticode-signed, also self-signed
  (`CN=Frazaro Dev Signing`), so SmartScreen does not trust it on its own.
- **Interpret needs no VBA-project access.** Compile needs *Trust access to
  the VBA project object model*, which Office denies by default [2].
  Frazaro never changes that setting, and Compile refuses in words without
  it (`src/VLA_IDE.bas`). Leaving it off costs only Compile.

## 2. What it installs and writes

| What | Where | Removed on uninstall? |
|---|---|---|
| The add-in | Standalone: one `.xlam`, anywhere. Installer: `%AppData%\Frazaro\` (`.xlam` and two `.vla` grammar files), per-user, no admin rights, uninstall entry in HKCU [3]; no services, tasks, drivers, shortcuts or `[Run]` (`installer/Frazaro.iss`) | Yes: what Frazaro installed. A file a person put in the install folder stays, and the folder with it (before `0.16.0` the Windows uninstaller deleted the folder with everything in it). Beside a standalone copy a `scripts` folder stays (its dialog says so) |
| Excel registration | An `OPEN`/`OPENn` value under `HKCU\…\Office\<ver>\Excel\Options`, as Excel's Add-ins dialog writes. Excel itself keeps an add-in it knows and has not ticked under `…\Excel\Add-in Manager` | Yes, only its own, in whatever form Excel wrote the entry, the entries after it moved down (SEC.33). The Windows uninstaller removes the `Add-in Manager` value too; after a standalone uninstall Excel may still list the name, unticked, and offers to drop it when it is chosen |
| Consents | `HKCU\Software\VB and VBA Program Settings\Frazaro` [4]: raw-VBA consents, phrasebook-path approvals | Yes, by either uninstall (SEC.33). The key is the Windows account's, shared by every copy of Frazaro on it |
| Console history | `%AppData%\Frazaro\history.txt`: the last 500 commands run in Frazaro's console; a command that names a password, a secret, a token, an API key or a credential is never written | Yes, by either uninstall (SEC.33); the console's *Clear History* removes it sooner |
| In the workbook | Program and output sheets; very-hidden Undo snapshots (`VLAu_*`) and an unrecognized-sentence log (`VLA_Log`), which keeps no sentence that names a password, a secret, a token, an API key or a credential (SEC.21); document properties, one of which holds the full paths of phrasebooks loaded. All of it travels with a workbook that is shared, and nothing in the product removes it yet (SEC.27, open). Compile only: `Frazaro_EN_Runtime`, a module per program, two `VLAt_*` names | No, by design: compiled workbooks run without Frazaro |
| Temp file | `%TEMP%\VlaSelfDelete.ps1`, written by the standalone uninstall to delete the add-in's file once Excel has let go of it | Yes: it deletes itself when it ends (SEC.33), and the Windows uninstaller removes one an older version left |

*The uninstaller's one question (SEC.33).* Before it removes anything, the
Windows uninstaller asks whether Excel is running in the person's Windows
session: a lookup of Excel's window, then a query of the PC's own list of
processes through WMI, for which it declares one `kernel32` function,
`GetCurrentProcessId`. Both stay on the PC. It removes nothing while Excel
runs, and a silent uninstall then ends with exit code 1. The installer's
scripts have no `[Run]` or `[UninstallRun]` section, no download API and
no URL, which `tools/check_no_network.ps1` holds for every script in
`installer/`.

## 3. What it can reach

**Frazaro's own code makes no network connection.** It has no HTTP client,
socket or download API, and its only direct Windows API calls are four
`user32` window functions. It has no update check and no telemetry, by
standing decision (SD-13). `tools/check_no_network.ps1` pins this on every
push (CI) and before every release, and fails if a route outward appears
that this table does not name. Except through a `raw` rule or Compile's
SEC.12 (both below), programs reach outside the workbook only this way:

| Route | What happens | Control today |
|---|---|---|
| Files | Open, save-as, save-copy at a path the program names; print; PDF export; sheet passwords | Interpret: refused if internet-marked (SEC.8), else unprompted (SEC.7). On both backends a workbook that `Open workbook …` opens gets the Trust Center's own answer about its macros, as one opened by hand does (SEC.20, SEC.24). Compile: not gated by SEC.8; a program row written in VLA can still call Excel's own open, which runs the opened workbook's macros unasked (SEC.30, open), as the standalone export's open of its own copy does (SEC.23, open) |
| Mail | An Outlook draft, optionally with a local file attached, shown for the user to send; never sent | As Files |
| "Refresh everything." | Refreshes the workbook's *existing* external data ranges and PivotTables [5], wherever they point; Frazaro adds no connection | **None.** Not SEC.8-gated; not yet a filed item |
| Formulas | A formula the program writes into a cell (`Put formula … into …`) or changes (`Replace … in the formulas of …`, SEC.19), which Excel then evaluates | **Refused by name before anything is written (SEC.15):** a formula that calls `WEBSERVICE` ("returns data from a web service on the Internet or Intranet" [6]), `FILTERXML`, `HYPERLINK`, `RTD`, `IMAGE`, `STOCKHISTORY`, an Excel 4.0 macro function that starts a program or a DLL or holds a DDE conversation, `SEND.MAIL`, Google Sheets' `IMPORT*` and `GOOGLE*` fetches or LibreOffice's `DDE`, or that holds a DDE link (`=cmd\|…!…`). One sink on both backends (`VlaSetFormula`) and in `frazaro build`; the list is data, held equal in both implementations by a check on every push. Nothing that ships calls Excel's own Replace: a program row written in VLA that asks for it gets Frazaro's own replace, under the same check (SEC.22). A value a program writes is never a formula under Interpret: a text beginning `=`, `+`, `-` or `@` is written as text, one copied from a cell or written in a list too (SEC.4, SEC.26). Compile: a compiled program writes its values, and that Replace, itself (SEC.30, open) |
| Other programs | Word (macros force-disabled) to import a `.doc`/`.docx` (SEC.13) — in a hidden instance Frazaro starts and quits for that one read, never a Word you have open, whose settings and documents it does not touch (SOP.1); a `.pdf` is refused rather than converted. Uninstall runs the uninstaller, or for a standalone copy a hidden `powershell -ExecutionPolicy Bypass` script deleting the `.xlam` (endpoint security may flag it) | User-initiated only |

**Inside Excel**, Interpret reaches only a fixed, named list of object-model
members and refuses anything else in words (SEC.1;
[THREAT_MODEL.md](THREAT_MODEL.md) §1.1). A **phrasebook** (grammar file)
can contain a `raw` rule: arbitrary VBA with full privilege. Such a
phrasebook loads only after a consent dialog naming it (SEC.2) or a
remembered consent, and SEC.10 below is how a sent workbook can carry
one. Phrasebooks found beside, or remembered by, a workbook need this
computer's approval (SEC.9). The built-in phrasebooks contain no
`raw` rule and are audited at build time. Older text's "zero-trust
runtime" means *no trust prompt*, not least privilege (THREAT_MODEL §0).

*Added 2026-12-18 (`SEC.35`; written again the same day, when its guard was
built; the item open).* Everything above is what a **program** reaches. A
**formula** needs no program. Excel lets a cell of any open workbook call a
public function of a loaded add-in by its name. Until `0.16.0` Frazaro's
were not closed against that, and one read a text file and returned its text
to the cell: measured on the development workbook, a formula typed into a
new workbook showing a file of the Windows folder. A workbook that holds
such a formula holds no macro, so Excel's macro settings are not asked about
it, and no control in the table above stands in the way. Since `0.16.0` the
control is Frazaro's own: every public function a formula could call is one
of its worksheet functions, or refuses a cell (the cell shows `#VALUE!` and
nothing is done), or computes from its arguments alone, or is listed with
the reason it stays open, and a check of the repository fails when a new
function is none of these (`tools/check_sec35_cell_callers.ps1`). Not yet
measured: who Excel says is calling when the formula stands in a name, a
conditional format or a validation rule, and what a button drawn on a sheet
of a workbook that arrives may run when it is clicked. Until they are, open
a workbook from anyone you would not accept a macro from with Frazaro
unticked in Excel's Add-ins box: an add-in that is not loaded answers no
formula ([THREAT_MODEL.md](THREAT_MODEL.md) §6).

*Added 2026-10-05 (`PORT.8`, slice 8d).* The command-line door reads a
workbook's file with no Excel on the machine and can be asked where its
risks are: `frazaro audit model.xlsx` lists constants typed over a column
of formulas, formulas inconsistent with their neighbours, unused names,
references to empty cells, hidden sheets and links to other workbooks, one
finding a line; `frazaro diff old.xlsx new.xlsx` lists what changed between
two files; `frazaro reflect model.xlsx` prints what the file holds. All
three read and never write, make no connection, and print counts alone
with `--counts` for a file whose contents must not leave the machine
(`cli/README.md`).

## 4. Security items as of 0.5.6

Findings from reading the code, not exploits anyone has run; no external
review yet (SEC.6, open). Until the open items close, load phrasebooks
only from people you would accept a macro-enabled workbook from.

- **Open:** SEC.3 (generated code does not record which phrasebook
  introduced it), SEC.7 (no permission prompt on external-effect verbs),
  SEC.10 (workbook-scope consent lives in the workbook, so a sent one can
  arrive pre-consented).
- **Closed in 0.8.0:** SEC.15 (a formula a program writes is screened; one
  that reaches outside the workbook on its own is refused by name, as the
  Formulas row above says).
- **Accepted, reasons on record:** SEC.12, SEC.17 (Compile only, behind
  the §1 setting); SEC.14 (a program can hang Excel, which Ctrl+Break
  stops, or nest deep enough to crash it); SEC.16 (replacing the grammar
  files beside the add-in needs code already running as the user).
- **Closed:** SEC.1, 2, 4, 8, 9, 11, 13. File, line and fix for each:
  [BETA_REARVIEW.md](BETA_REARVIEW.md).

## 5. Updates, removal, reporting

**No automatic updates, by design.** A fix ships as a new release with a
security block in its notes; nothing reaches an installed copy on its own.
To hear about fixes, watch the
[GitHub repository](https://github.com/Spreadsheet-Company/Frazaro) for
releases [7]; the running version shows on the *What can I say?* sheet.

**Removal:** an installed copy is removed by the Windows uninstaller
(Settings → Apps, or the ribbon's **Uninstall Frazaro**, which starts it):
it asks for Excel to be closed, then removes the files it installed, the
add-in's entries in Excel's two lists of add-ins, the phrasebook approvals
and the console's history. A file a person put in the install folder is
left there, with the folder. A standalone copy is removed by the ribbon's
**Uninstall Frazaro**: it deregisters the add-in, forgets the approvals
and the history, closes the add-in and deletes its file. The self-delete
and the uninstaller were each tested live (`DEPLOY.md`). What stays is in
§2.
**Report** security issues to `english@spreadsheet.company`, acknowledged
within 3 business days ([SECURITY.md](SECURITY.md)).

*Sources (Microsoft unless named), accessed 2026-09-10:*
[1] [Macros from the internet are blocked by default in Office](https://learn.microsoft.com/en-us/microsoft-365-apps/security/internet-macros-blocked) ·
[2] [Enable or disable macros in Microsoft 365 files](https://support.microsoft.com/en-us/office/enable-or-disable-macros-in-microsoft-365-files-12b036fd-d140-4e74-b45e-16fed1a7e5c6) ·
[3] [Inno Setup: Non Administrative Install Mode](https://jrsoftware.org/ishelp/topic_admininstallmode.htm) ·
[4] [SaveSetting statement](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/savesetting-statement) ·
[5] [Workbook.RefreshAll method](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.refreshall) ·
[6] [WEBSERVICE function](https://support.microsoft.com/en-us/office/webservice-function-0546a35a-ecc6-4739-aed7-c0b7ce1562c4) ·
[7] [GitHub: About notifications](https://docs.github.com/en/subscriptions-and-notifications/concepts/about-notifications)
