# Frazaro privacy policy

*Draft of 2026-12-11, not yet in effect. The day it is published stands
here as its effective date.*

Frazaro is an add-in for Microsoft Excel, published by Spreadsheet Company
LLC ("we"). This policy says what Frazaro keeps, where it keeps it, what
reaches us, and what you can do about each. It covers the Frazaro add-in,
the Frazaro web page and the `frazaro` command-line tool.

## In short

- **Frazaro works on your computer and sends nothing anywhere.** It makes
  no network connection. It has no telemetry, no crash reports, no update
  check, no account, no license check and no advertising.
- **We receive only what you send us yourself**, such as an email, or a
  report you paste into one.
- **Frazaro keeps some things on your computer and inside your workbook**
  so that it can work. What is inside a workbook goes wherever the
  workbook goes. If you share workbooks, read
  [What Frazaro keeps in your workbook](#what-frazaro-keeps-in-your-workbook).

## What Frazaro keeps on your computer

None of this leaves your computer. All of it is kept under your own
Windows account.

| What | Where | What it holds | How to remove it |
|---|---|---|---|
| Console history | `%AppData%\Frazaro\history.txt` | The last 500 commands you ran in Frazaro's console (the ribbon's *Open CLI*). A command that names a password, a secret, a token, an API key or a credential is never written to the file. | The console's *Clear History* button, or uninstalling Frazaro. |
| Your answers about phrasebooks | The Windows registry, under `HKCU\Software\VB and VBA Program Settings\Frazaro` | For each phrasebook file Frazaro asked you about: the file's full path, a fingerprint of its contents, and your answer. For each phrasebook whose raw VBA you allowed on this computer: a fingerprint of its contents. | The ribbon's *Forget Phrasebook Approvals* clears the answers about files. Uninstalling Frazaro removes the whole key. The key is kept for your Windows account and not for one copy of Frazaro, so a second copy you keep will ask you again. |
| The add-in's registration | Excel's own settings in the registry | The location of the add-in file, so that Excel loads it. | *Uninstall Frazaro*, or Windows Settings, Apps, or Excel's Add-ins dialog. |
| The add-in itself | `%AppData%\Frazaro\` when installed; wherever you put the file otherwise | The add-in and its two grammar files. | *Uninstall Frazaro*, or Windows Settings, Apps. A file you put in that folder yourself is not Frazaro's, and an uninstall leaves it there. |
| A short-lived script | `%TEMP%\VlaSelfDelete.ps1` | Written when a copy that was not installed removes itself. It names the add-in file's location, deletes that file once Excel has let go of it, and then deletes itself, within about ten seconds. | Nothing to do. A version before 0.16.0 left the script behind: delete that file by hand, or let the Windows uninstaller remove it. |

A phrasebook is a file that teaches Frazaro new sentences. A fingerprint
is a SHA-256 digest: a number worked out from a file's contents, from
which the contents cannot be recovered.

## What Frazaro keeps in your workbook

These are saved inside the workbook file. **Anyone you give the workbook
to receives them**, and can read them with Excel's own tools, although
some are on hidden sheets.

| What | Where in the workbook | What it holds |
|---|---|---|
| Your program and what it wrote | The program sheets (named *Frazaro* unless you name them), the *Output* sheet, and any sheet your program writes to | The sentences you wrote and the results. |
| Undo copies | Hidden sheets whose names begin `VLAu_`, `VLAd_` and `VLAs_` | A copy of each sheet a program names, from version 0.16.0 its own program sheet excepted, **as it was before the program last ran**; an empty sheet marking each sheet the program made or was about to make; and a list of the workbook's sheet names. They are replaced the next time that program runs, and kept until then. |
| The log of sentences Frazaro did not understand, or refused | A hidden sheet named `VLA_Log` | For each such sentence: the time, its row, the sentence as you typed it, and Frazaro's message. It holds up to 2,000 entries; past that the oldest 1,000 are dropped. From version 0.16.0 a sentence that names a password, a secret, a token, an API key or a credential is not kept. A workbook used with an earlier version may still hold such a sentence. |
| The phrasebooks you loaded | A document property named `VLA_LoadedPhrasebooks` | The full path of each phrasebook file you loaded into this workbook. A path usually includes your Windows user name. |
| A raw-VBA consent "for this workbook" | A document property whose name begins `SEC2RawConsentV2` | A fingerprint of the phrasebook you allowed. |
| Where a program came from | Cell A1 of a program sheet you loaded from a file | That file's full path. |
| Compiled code, only if you use *Compile* | VBA modules (`Frazaro_EN_Runtime` and one for each program) and two names beginning `VLAt_` | Your program as VBA, and the helper code it calls. |

Two things follow from the Undo copies and the log that are easy to miss.
If a program deleted or replaced data, the earlier data is still in the
workbook, in the Undo copy. And a sentence you typed and then corrected
may still be in the log.

**To share a workbook without any of this**, copy the sheets you mean to
send into a new workbook: select their tabs, right-click, choose *Move or
Copy*, pick *(new book)*, and tick *Create a copy*. The new workbook holds
only those sheets.

**To remove it from a workbook you keep:**

1. Press Alt+F11 to open the Visual Basic editor. In the list of sheets
   on the left, select each sheet named `VLA_Log` or beginning `VLAu_`,
   `VLAd_` or `VLAs_`. In the Properties window (F4), set *Visible* to
   *-1 - xlSheetVisible*. Back in Excel, delete those sheets.
2. Choose File, Info, Properties, Advanced Properties, and on the *Custom*
   tab delete `VLA_LoadedPhrasebooks` and any property beginning
   `SEC2RawConsentV2`.

Deleting the Undo copies means *Undo Last Run* can no longer put that run
back. Frazaro has no command yet that does these steps for you; it is
listed among the open items in the project's README.

## What leaves your computer

Nothing, unless you send it or you run a program that does.

- ***Copy Diagnostic Report*** puts a report on your clipboard and sends
  it nowhere. It holds Frazaro's version, the names of the phrasebook
  files this computer has answered for and of the files your programs
  were loaded from (file names without their folders, from version
  0.16.0), and the log described above: the sentences Frazaro did not
  understand, or refused, and what it said about each. Read it before
  you paste it into an email, since it holds your own sentences.
- ***Export Phrasebook Test Coverage*** writes a file where you choose
  and sends it nowhere. Beside each rule it lists, it names the phrasebook
  file the rule came from by its full path, and a path usually includes
  your Windows user name. Read it before you share it.
- ***What changed?*** reads two workbooks you have open and writes a
  list of what differs between them on a sheet of a new workbook, which
  it does not save and sends nowhere. It changes neither workbook and
  opens no file. The list holds what the changed cells held before and
  after, so it is as confidential as the two workbooks are. Its links to
  the changed cells hold the two workbooks' full paths, and a path
  usually includes your Windows user name. Read the list before you
  share it.
- **A program you run does what its sentences say.** A program can open
  and save files at the places it names, print, export a PDF, and put a
  draft in Outlook for you to send; Frazaro never sends mail itself. A
  program can refresh the data connections your workbook already has,
  which contact whatever those connections point to. Frazaro refuses to
  write a formula that reaches outside the workbook on its own, such as
  one that calls `WEBSERVICE`.
- **A phrasebook marked `raw` contains VBA code, which can do anything
  VBA can.** Frazaro asks before loading one. Load a phrasebook only from
  someone you would accept a macro-enabled workbook from.
- **Reading a Word document** as a program opens it on your computer, in
  a copy of Word that Frazaro starts and closes, with the document's
  macros turned off.

Excel, Windows, Outlook and Word are Microsoft's, and Microsoft's privacy
statement covers what they do.

## The web page and the command-line tool

The Frazaro web page (`frazaro.spreadsheet.company`) is one file that runs
in your browser. What you type into it is translated in your browser and
is not sent to us or to anyone. The page sets no cookies, uses no
analytics, and stores nothing in your browser. It is served by GitHub
Pages, so GitHub's servers see your request as any web server does, under
GitHub's privacy statement. We do not receive those records.

The `frazaro` command-line tool reads the files you name and writes the
files you ask for. It makes no network connection.

## What we receive, and what we do with it

- **Email you send us** at `english@spreadsheet.company`, for support or
  to report a security problem: your address, what you wrote, and
  anything you attached or pasted, such as a diagnostic report or a
  workbook. We use it to answer you, to find and fix the problem, and to
  improve Frazaro. When a sentence you sent shows us something Frazaro
  should learn to read, we may add a sentence like it to the project's
  public tests, without your name and with any names, figures or other
  details of yours changed.
- **What you post in public**, such as an issue on the project's GitHub
  page, is public, and GitHub's privacy statement covers it.
- **The Microsoft Store.** If you get Frazaro from the Store, Microsoft
  handles the download and any payment under its own privacy statement.
  Microsoft shows us totals, such as how many times Frazaro was
  installed, and whatever ratings and reviews it shows everyone. It does
  not give us your name, your email address or your payment details.

We do not buy information about you, and we do not combine what you send
us with information from anywhere else.

## Who else sees it

We do not sell or rent what you send us, and we do not share it for
advertising. It is held in our mailbox, which an email provider hosts for
us. We would disclose it if the law required us to.

## How long we keep it

We keep email for as long as it is useful for supporting you and for the
record of how a problem was fixed. Ask us to delete what you sent and we
will, unless the law requires us to keep it.

What Frazaro keeps on your computer and in your workbooks stays until you
remove it, as the tables above say.

## How it is protected

What Frazaro keeps on your computer is protected by your Windows account,
and what it keeps in a workbook is as protected as the workbook is.
Frazaro does not encrypt either. If a workbook holds something
confidential, protect or share the workbook as you would without Frazaro,
and remove what Frazaro keeps in it first.

Our mailbox is open only to us.

## Your choices

- You can use Frazaro without ever contacting us.
- You can remove everything Frazaro keeps, as the sections above say.
- You can ask what we hold that you sent us, ask for a copy, ask us to
  correct it, or ask us to delete it. Write to
  `english@spreadsheet.company`. If the law where you live gives you
  further rights over your personal information, we will honor them for
  anything we hold.

## Children

Frazaro is a tool for people who work in spreadsheets. It is not directed
at children, and we do not knowingly receive personal information from
children under 13. If you believe a child has sent us some, write to us
and we will delete it.

## Changes to this policy

When this policy changes, the new text replaces this one and the date at
the top changes with it. Frazaro is an open-source project, so every
earlier version of this page stays in the project's public history.

## Contact

Spreadsheet Company LLC
`english@spreadsheet.company`
