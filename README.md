# Outlook Email Extractor for Adobe

A VBA macro for **classic Outlook on Windows / Microsoft 365**. One macro copies years of email into a backup folder and keeps it up to date:

- **`Email Archive.pdf`**, an **Adobe PDF Portfolio** that holds every email as a PDF, each followed by its attachments, in folders named like your Outlook folders. Open it in Adobe Acrobat or the free Acrobat Reader to sort, preview and search all your mail and attachments, much as in Outlook.
- **`Email Archive (EML).pdf`**, a second portfolio with the same emails as **`.eml` files**, the standard email format that every mail program opens, each with its attachments inside.
- In both portfolios every email is named by **the day it was received or sent, then its subject**: `2019.03.14 Received - Budget for Q2`, `2019.03.15 Sent - Re Budget for Q2`. Its attachments follow it as `2019.03.14 Received - Budget for Q2 - Budget.xlsx`.
- **`Email Files`**, the originals for legal purposes: the exact Outlook copy of every email (`.msg`), its `.eml` copy, and every attachment as it was sent, each with a searchable PDF beside it, in the same folders as in Outlook. Windows Search and Adobe Acrobat can index all of it.
- **`Logs`**, event logs that trace every step and every problem back to its email.

Run it again whenever you like: it adds only what is new and brings both portfolios up to date.

- **Your mailbox is never changed.** The macro only reads from Outlook and writes copies to disk. [Details below.](#your-mailbox-stays-untouched)
- **Your folders are kept.** Every Outlook folder and custom subfolder appears under the same name, in `Email Files` and inside the portfolio.
- **Tidy up Outlook whenever you like.** Emails you move to other folders, and folders you rename, move in the backup too at the next run. [Details below.](#moving-emails-in-outlook)
- **One bad email can't stop it.** Each step is noted on disk before it starts, so if Word or Outlook gets stuck on an email, the program goes around it. [Details below.](#if-it-gets-stuck)
- **Made for Microsoft environments.** It uses only Microsoft's own components and no Win32 API calls, scripts or command lines, so it runs on managed Microsoft 365 PCs. [Details below.](#microsoft-environment)
- **Nothing to download or install.** The whole program is text that you copy from this page and paste into Outlook's own VBA editor: no download, no installer, no add-in, no admin rights, and no `.bas` file for an email filter to strip. [How, step by step.](#copy-and-paste-nothing-to-download)

```
D:\MailBackup\
├── Email Archive.pdf                ← start here: the emails as PDFs, in folders like Outlook's,
│                                       named "2019.03.14 Received - Budget for Q2.pdf" …
├── Email Archive (EML).pdf          the same emails as .eml files, attachments inside
│                                       (a very big archive goes on in "… - part 2.pdf" …)
├── Email Files\                     the originals, for legal purposes, exactly like Outlook:
│   └── me@company.com\Inbox\Client A\
│       ├── 2019-03-14_091205 - Ann Smith - Budget for Q2.msg       exact Outlook copy
│       ├── 2019-03-14_091205 - Ann Smith - Budget for Q2.eml       the same email as a standard .eml
│       ├── 2019-03-14_091205 - Ann Smith - Budget for Q2.pdf       the email as a searchable PDF
│       └── 2019-03-14_091205 - Ann Smith - Budget for Q2 [attachments]\
│           ├── Budget.xlsx                                         the attachment as it was sent
│           └── Budget.xlsx.pdf                                     its searchable PDF copy
├── Logs\
│   ├── Events.log                   every run, step by step
│   ├── Problems.log                 only the warnings and errors, each naming its email
│   └── SetupCheck.txt               the check of this PC from the first run
├── READ ME - How to use this backup.txt
└── _System\                         the macro's own records: the index of what is done (leave it alone)
```

## Copy and paste: nothing to download

The whole program is the text of one file, [`OutlookEmailExtractor-VBA.txt`](OutlookEmailExtractor-VBA.txt). You copy it from this page into Outlook. Nothing is downloaded, unzipped or installed, so it works where downloads are not allowed.

1. Open [`OutlookEmailExtractor-VBA.txt`](OutlookEmailExtractor-VBA.txt) here on GitHub.
2. Click the **Copy raw file** button: the two overlapping squares at the top right of the code. The whole program is now on your clipboard.
   - No button? Click anywhere inside the code, press **Ctrl+A**, then **Ctrl+C**.
   - Or click **Raw**, which shows the text as a plain page, and press **Ctrl+A**, then **Ctrl+C**.
   - Do not use *Download raw file*: you never need the file itself, only its text.
3. In Outlook press **Alt+F11**, choose **Insert > Module**, click inside the new module, press **Ctrl+A**, then **Ctrl+V**, then **Ctrl+S**.
4. Press **Alt+F8**, choose **ExportEmailsToBackup** and click **Run**.

That is the whole installation. If macros are blocked, see [Install](#install-about-2-minutes) step 1 and [On a locked-down PC](#on-a-locked-down-pc).

## Try it first: the one-month test version

[`OutlookEmailExtractor-TEST-last-month.txt`](OutlookEmailExtractor-TEST-last-month.txt) is the same program, set to archive only the emails of the **last 31 days**, so a first try takes minutes instead of hours.

1. Copy and paste it exactly as [above](#copy-and-paste-nothing-to-download), into a new module.
2. Press **Alt+F8**, run **TestExportLastMonth**, and choose a **new, empty folder** for the test backup, such as `D:\TestBackup`.
3. Look at what it made: both portfolios, `Email Files` and the logs.
4. When you are happy, open the same module, press **Ctrl+A**, paste the real program over it, save, and run **ExportEmailsToBackup** with the backup folder you want to keep. The test folder can then be deleted.

Its macros have names of their own and it remembers its own folders, so it is never mistaken for the real program. For another number of days, change `ONLY_NEWER_THAN_DAYS` near the top of it.

## Quick start

1. Copy all of [`OutlookEmailExtractor-VBA.txt`](OutlookEmailExtractor-VBA.txt) and paste it into a new module in Outlook's VBA editor, as [above](#copy-and-paste-nothing-to-download).
2. Run **ExportEmailsToBackup** (Alt+F8), choose a folder or a whole mailbox, choose the backup folder, and leave it running. The first run in a backup folder starts by checking Word, Excel, PowerPoint and the folder on *this* PC. A small progress window shows a bar with the percentage, the time left, what it is doing and when to check on it; close that window to stop safely. The message at the end says how many of your emails are in the backup, and why any are not.
3. Open **`Email Archive.pdf`** (or **`Email Archive (EML).pdf`**) in Acrobat or Acrobat Reader.
4. Run **ExportEmailsToBackup** again whenever you like. It asks one question, *Update as last time?*, adds what is new and brings both portfolios up to date. That is the whole routine: one macro, run regularly.

## Microsoft environment

The macro is built for Windows 10/11 with Microsoft 365 Apps or Office 2010–2024, 32- or 64-bit, including company-managed PCs.

- **Only Microsoft components:**
  - Outlook, Word, Excel and PowerPoint, through their normal automation;
  - the Windows *Scripting Runtime* (`FileSystemObject`, `Dictionary`);
  - *ADO* (`ADODB.Stream`);
  - the Windows Shell.

  The portfolio is written by the macro itself. Adobe Acrobat or the free Acrobat Reader is needed only to open it.
- **Nothing that managed PCs usually block:**
  - no Win32 API calls (`Declare`), which Microsoft Defender's attack-surface-reduction rule *"Block Win32 API calls from Office macros"* stops;
  - no VBScript, WScript, PowerShell, `cmd` or other processes;
  - no add-ins, no internet access, no registry tweaks.

  A test in `tests/` enforces this.
- **Your Office settings are left as they were:** the copies of Word, Excel and PowerPoint that the macro starts are hidden and closed at the end. If Windows hands it a Word or PowerPoint you already have open, it borrows it, puts its settings back, and leaves it open.
- **Exchange / Exchange Online / Microsoft 365 mailboxes, shared mailboxes, Online Archives and PST files** all work: pick them in the folder picker. Folders are listed with Outlook's fast *Table* lookup and only new emails are opened one at a time, so Exchange's limit on open items is never reached.
- **OneDrive:** choose a backup folder *outside* OneDrive, such as `D:\MailBackup` or `C:\MailBackup`. Otherwise the whole backup is uploaded and synced. The macro warns you if you pick one inside.
- **Macro security:** if your PC only allows signed macros, sign the project yourself; see [On a locked-down PC](#on-a-locked-down-pc).

## On a locked-down PC

The macro is made to be installed by you alone, on a PC where IT decides what can be installed and what gets through email.

- **Nothing to download, install or import.** The program is text, pasted into the VBA editor that is part of Outlook. It needs no admin rights and puts no files on the PC except the backup you make.
- **No `.bas`, `.vbs` or other code files.** Email and Teams filters strip those, so there is none: the code is a `.txt` file, and you only ever need its text.
- **Only components every Office PC already has**, and nothing that the usual Microsoft Defender rules for Office macros block (see [Microsoft environment](#microsoft-environment)).

**Getting the text onto the PC.** Open [`OutlookEmailExtractor-VBA.txt`](OutlookEmailExtractor-VBA.txt) on GitHub and click *Copy raw file*. If GitHub is blocked where you work, carry the text in another way:

| Works | Does not work |
|---|---|
| A `.txt` file: as an email attachment, on a USB stick, in OneDrive or Teams. | A `.bas` or `.vba` attachment: filters remove it. |
| Pasted into a Word document or a OneNote page. The VBA editor does not mind lost indentation or a changed font. | Pasted into the body of a **plain-text email**: Outlook wraps those at 76 characters, which breaks many of the lines. |
| Pasted into an HTML email or a Teams message. Check the result as below. | |

After pasting into the VBA editor, choose *Debug > Compile Project*. If nothing happens, the text arrived whole. If a line is marked red, it was broken on the way: copy the text again from the file.

**What can still be in the way:**

| The PC… | You see | What you can do |
|---|---|---|
| lets you change the macro setting | The macros are not listed in Alt+F8, or Outlook says macros are disabled. | *File > Options > Trust Center > Trust Center Settings… > Macro Settings > Notifications for all macros*, then restart Outlook. |
| has that setting greyed out, at *digitally signed macros only* | The same, and the setting cannot be changed. | Sign the project yourself with a certificate you make: see the [FAQ](#faq). Two minutes, no admin rights. |
| has *Disable all macros without notification* set by policy | The same, and signing does not help. | Nothing. Only IT can change that. |
| has no VBA editor | Alt+F11 does nothing, or the editor has no *Insert > Module*. | Nothing. VBA was removed from Office or switched off by policy. |
| only has the *new Outlook* | There is no VBA editor. | Switch to classic Outlook with the toggle at the top right of new Outlook. If the toggle is gone, classic Outlook was removed and no macro can run. |
| runs Defender's attack-surface-reduction rules | The setup check reports a part that fails, for example attachments that cannot be saved. | The macro uses nothing those rules block. If a part fails all the same, the check names it; the rest still works, and the emails concerned are marked *Partial*. |

## How it works

All the code is in one file, [`OutlookEmailExtractor-VBA.txt`](OutlookEmailExtractor-VBA.txt), which you paste into a single module. It is laid out in the same blocks as the system design:

| Block | What it does |
|---|---|
| **1 Global configuration** | All settings, and the paths: `Email Files` mirrors the Outlook folders and custom subfolders. Also `CleanFileName`, `EnsurePathExists`, and the time stamp `yyyy-mm-dd_hhmmss`. |
| **2 Staging & transaction safety** | Each email is built in its own staging folder (`_System\Staging\txn_…\email\`, `\attachments\`). A file gets a `.success` flag only once validated, and nothing reaches `Email Files` before that. A failed email stays in staging and is tried again in the next run; after 3 failed runs it is skipped. The step being done is noted there too, so that a run that got stuck is not stuck again. |
| **3 Commit engine** | Moves the flagged files into `Email Files`: the `.msg` copy, the email PDF, the attachments and their PDF copies. Nothing is ever overwritten. Every commit is journaled, so one cut short by a crash is undone on the next run. |
| **4 Conversion engine** | The email itself goes through its HTML and Word, and rich-text email through Outlook's RTF copy. Word, RTF and text attachments use Word's `ExportAsFixedFormat`, Excel uses Excel's `ExportAsFixedFormat`, and PowerPoint uses *SaveAs PDF*. Attached emails are converted like emails. PDFs are used as they are; pictures, archives and anything else are kept as the original. An email Word cannot lay out gets a simple PDF of its text instead. Each program is restarted every 100 files and closed at the end. |
| **5 Validation & retry** | A PDF must exist, be at least 2 KB, and have a `%PDF` header and `%%EOF` end. Each conversion gets up to 3 attempts, with a cool-down and a fresh copy of the program between them. |
| **6 Logging** | The event logs (`Events.log`, `Problems.log`), the index of archived emails (`_System\EmailIndex.tsv`), and the progress window. |
| **7 Master orchestration** | The macros and the flow: bring Outlook up to date → list the folders → skip what is done → stage → convert → validate → commit → index → clean staging → repeat. At the end it makes the `.eml` copies and brings the portfolios up to date. |
| **8 The portfolios** | `Email Archive.pdf` and `Email Archive (EML).pdf`, made from `Email Files` by the PDF Portfolio writer at the end of the same code (Block 8b). Acrobat is not needed for this. Block 8a makes the `.eml` copies: plain VBA writes the standard email format (MIME, UTF-8, base64), from the `.msg` copy on disk. |

| Status | Meaning |
|---|---|
| **Success** | The email PDF, the `.msg` copy, every attachment, and every PDF copy that could be made were validated and archived. |
| **Partial** | The email PDF was archived, but it shows only the text (Word could not lay out the email in full), or the `.msg` copy, an attachment or one of its PDF copies failed. The failed part stays in `_System\Staging\_Failed`, with a `FAILED.txt` explaining why, and `Logs\Problems.log` names it. |
| **OriginalOnly** | No PDF could be made of the email (for example, Word is missing or the email is encrypted). Its `.msg` copy and attachments were still archived. |

### The portfolios

Both portfolios are made after every run from the files in `Email Files`:

| | Holds | Best for |
|---|---|---|
| **`Email Archive.pdf`** | every email as a PDF, followed by its attachments: the original as it was sent, and its searchable PDF copy (`PORTFOLIO_ATTACHMENTS` can keep just one of the two). An email that could not be made into a PDF is there as its `.msg`. | previewing and searching in Acrobat or Reader |
| **`Email Archive (EML).pdf`** | every email as an `.eml` file, with its attachments inside it | opening emails in Outlook or any other mail program, and handing them on in a standard format |

In both:

- **Folders** named like your Outlook folders: the mailbox at the top, then *Inbox*, *Inbox › Client A* and so on.
- **Names** that start with the day and say which way the email went, then its subject: `2019.03.14 Received - Budget for Q2.pdf`, `2019.03.15 Sent - Re Budget for Q2.eml`. An email is *Sent* when it is in a *Sent Items* folder or comes from one of your own addresses, and *Received* otherwise. Its attachments are named after it (`2019.03.14 Received - Budget for Q2 - Budget.xlsx`), so they stay together when sorted by name. Two emails with the same name in one folder get ` (2)`.
- **Columns** Date, Received/Sent, From, Subject, To, Attachments, Type, Status, File name and Size, sorted newest first. Cc, the sender's address and the Outlook folder are stored too.

A portfolio is only rewritten when its emails have changed, so a run that finds nothing new is quick. A new version is always written beside the old one and only then put in its place: a run that stops part-way never leaves you without a portfolio.

**The `.eml` copies** are made at the end of each run, from each email's exact `.msg` copy in `Email Files`, never from the mailbox. Each one has the email's sender, recipients, date with its time zone, subject, message ID, its text and HTML, the pictures in the text, and every attachment. `Email Archive.pdf` is brought up to date first, so a long batch of `.eml` copies never holds it up. Emails archived by an earlier version get their `.eml` copy in the next run. Encrypted and rights-protected emails get none: reading them could ask for a key, or store them decrypted, so their `.msg` copy keeps them as they are. `MAKE_EML_COPIES = False` turns the `.eml` copies and the second portfolio off.

**A very big archive** goes on in `Email Archive - part 2.pdf`, `part 3` and so on, oldest emails first, because one PDF file cannot grow past about 2 GB and Acrobat gets slow with many thousands of files in one portfolio. A part holds up to `MAX_PORTFOLIO_MB` (1,500 MB) and `MAX_PORTFOLIO_FILES` (5,000 files). New mail goes into the last part, so the older parts are usually left as they are. Adding older mail later, or deleting emails, moves the boundaries, and the parts after that are written again.

**Your changes in Acrobat are kept.** If you reorganise or delete things in the portfolio with Acrobat Standard/Pro and save it, your version stays as it is until new emails have to go into it. Then the macro writes a new one and keeps yours beside it as `Email Archive (your changes, <date>).pdf`.

### Folders and subfolders

Your Outlook folder structure is kept. For example, an email in `Inbox › Client A › Projects` ends up in `Email Files\<mailbox>\Inbox\Client A\Projects\`, and in the portfolio's folder `<mailbox> › Inbox › Client A › Projects`.

Folder names are kept exactly, with two exceptions:

- Characters Windows does not allow in folder names (`\ / : * ? " < > |`) become spaces.
- In the rare case that a deep folder tree would exceed Windows' 260-character path limit, names are shortened, starting where the path gets too long, and the shortening is noted in the log. Each shortened name ends in `~` and a six-character code made from the full name, for example `Correspondence with the planning c ~3f9a1c`. It is always done the same way: a folder keeps its name from run to run, subfolders always stay inside their parent, and two long names that start alike never share a folder. A short backup folder such as `D:\MailBackup` makes it rarer still.

Emails seen through a **search folder** are archived under the folder they are really in.

If you later move emails to other folders in Outlook, or rename a folder, the backup follows: see [Moving emails in Outlook](#moving-emails-in-outlook).

### Speed

The macro is built to run as fast and smoothly as Outlook allows:

- **Already-archived emails cost almost nothing.** Each folder is listed with Outlook's Table object, a few hundred rows at a time, which gives every item's ID and date without opening it. Only new emails are opened. A monthly run over years of mail spends its time on the new emails only.
- **The portfolio is rewritten only where something changed**, and new mail only ever changes its last part.
- **Office programs start once** and are reused, with a fresh copy every 100 files so long runs stay healthy. Remote pictures are never downloaded, so a slow web server can't hold things up.
- **Nothing endless goes to Word or Excel.** Forms, players and scripts in an email's page are taken out first; very long text files (`MAX_TEXT_CONVERT_MB`) and workbooks that would fill more than 1,000 pages (`MAX_EXCEL_PAGES`) are kept as originals.
- **PDFs are exported untagged** (`TAGGED_PDF = False`), which is noticeably faster. Text search in Acrobat works the same.
- **Small, quick checks:** staged files have short plain names, so validation reads only the start and end of each PDF, whatever its size.
- **It stays smooth:** Outlook keeps responding between emails, and brief file locks by virus scanners are retried instead of failing.

Expect about **1–2 seconds per new email**, plus a little more per converted attachment. For the very first run over a big mailbox, start it in the evening. You can stop and carry on whenever you like.

## Searching and indexing

| You want to… | How |
|---|---|
| Browse your mail like an inbox | Open **`Email Archive.pdf`** in Acrobat or Acrobat Reader, and double-click a folder. |
| Sort | Click a column heading; click again to reverse. It opens newest first. |
| Preview before opening | Click an email once and it shows in the preview area. Double-click to open it full size. |
| Search all emails **and** attachments | In the portfolio: **Edit > Advanced Search** (Shift+Ctrl+F), *In the current PDF Portfolio*. Attachments have searchable PDF copies. |
| Search the originals | Acrobat or Reader: *Advanced Search > All PDF Documents in* the `Email Files` folder. **Windows Search** too, once the backup folder is in *Indexing Options*. |
| Search years of mail instantly | Acrobat Pro: build a **full-text index** (*Index > Full Text Index with Catalog*) of `Email Files` once, and rebuild it after later runs. |
| Organise or delete | Acrobat Standard/Pro: folders, moving and deleting inside the portfolio. To remove an email for good, delete its files in `Email Files` (see below). **Outlook is never affected.** |
| Open the original email | Double-click its `.msg` in `Email Files`: it opens in Outlook, with its attachments. |
| Open an email in any mail program | In **`Email Archive (EML).pdf`**, double-click it (Acrobat asks first), or right-click > *Extract*. Or double-click its `.eml` in `Email Files`. |

Step by step: **[docs/ADOBE-GUIDE.md](docs/ADOBE-GUIDE.md)**.

## Event logs: tracing a problem

Every run writes to two logs in the backup's `Logs` folder, one line per event:

```
2026-10-13 20:41:02 | INFO  | === Outlook Email Extractor started (run 2026-10-13_204102) by ann on PC-0815, …
2026-10-13 20:41:14 | INFO  | Outlook is up to date (2 more items than at the start).
2026-10-13 20:41:16 | INFO  | New emails to archive: 61. In the backup already: 10,159.
2026-10-13 20:41:16 | INFO  | Folder: ann@example.com\Inbox (61 new of 10,220 items)
2026-10-13 20:41:19 | INFO  | Archived (Success): Email Files\ann@example.com\Inbox\2026-10-12_163000 - Bob Jones - Plans.msg | email: 2026-10-12 16:30, Bob Jones <bob@example.com>, "Plans", in ann@example.com\Inbox
2026-10-13 20:41:25 | WARN  | Excel could not convert 002.xlsx: … | email: 2026-10-12 17:05, Carol Diaz <carol@example.com>, "Figures", in ann@example.com\Inbox
2026-10-13 20:51:58 | INFO  | .eml copies: 61 made.
2026-10-13 20:52:40 | INFO  | Portfolio: Email Archive.pdf written (3,412 files, 812.4 MB).
```

- **`Events.log`** has everything: each run's start and settings, each folder, each email archived and where it went, retries, the portfolio, and the summary at the end.
- **`Problems.log`** has only the `WARN` and `ERROR` lines. Each one names the email it is about: its date, sender, subject and Outlook folder. Search the email in Outlook or in the portfolio by those.
- **`ERROR`** means something was not done: an email that was not archived, or a portfolio file that could not be written. The next run tries again; an email that fails in 3 runs is then skipped, and its parts stay in `_System\Staging` with a `FAILED.txt`.
- **`WARN`** means the run went on but something needs a look: for example an attachment that could not be converted (the email is still archived, as *Partial*), a conversion that had to be tried again, or an email skipped after 3 failed runs.
- The message at the end of a run counts the errors and warnings of that run.
- A log that grows past 20 MB is put aside as `Events until <date>.log`, and a new one is started.

## Your mailbox stays untouched

- The macro **only reads** Outlook items. It never calls `Save`, `Delete`, `Move`, `Copy`, `Display` or `Send` on a mailbox item and never sets a property of one. Every line that touches an item is marked `' READ-ONLY`, and a test checks this.
- Outlook is only asked to write copies to disk (`MailItem.SaveAs`, `Attachment.SaveAsFile`), to read properties, and to list folders.
- The **Outbox is never opened** (only whether something is in it is looked at): opening a message waiting to be sent can stop it being sent.
- **Nothing is ever sent.** A run starts with Outlook's own *Send/Receive*, the same as pressing F9, to have the newest mail. If anything is waiting in an Outbox, it doesn't, because that would send it. `CHECK_FOR_NEW_MAIL_FIRST = False` turns this off.
- For rich-text (RTF) emails, the body is never read through `HTMLBody`/`Body`. Outlook's own `.rtf` copy is used instead, because converting the body could mark an open email as changed.
- An attached email is converted from a **temporary copy of the `.msg` file on disk**, never from the mailbox. The `.eml` copies are made the same way, from a temporary copy of each email's `.msg`.
- **Remote content is never downloaded.** Pictures and style sheets on the internet or on network shares are removed before Word sees the email.
- Nothing is uploaded anywhere.

## Security of attachments

Converting an attachment means opening it in Word, Excel or PowerPoint. The macro opens it read-only, with macros disabled and links not updated. A password-protected file is skipped instead of prompting you. Even so, a deliberately malicious file can attack the program that opens it.

- **Old binary formats** (`.doc .dot .rtf .xls .ppt .pps`) are where most such attacks live, so by default they are **kept as originals only**. If your Office is fully updated and you want them searchable, set `CONVERT_LEGACY_OFFICE_TYPES = True`.
- Junk Email, Sync Issues, Conflicts and RSS Feeds are skipped.

## Requirements

- **Classic Outlook for Windows**: 2010 to 2024 or Microsoft 365, 32- or 64-bit. The *new Outlook* app and Outlook on the web cannot run macros. If you use new Outlook, switch back with the toggle at its top right while you run this.
- **Microsoft Word** makes the PDFs. **Excel** and **PowerPoint** convert their attachments, and are skipped if missing.
- To use the portfolio: **Adobe Acrobat Reader** (free) to browse, sort, preview and search it; **Adobe Acrobat Standard/Pro** to also organise and delete in it, and to build full-text indexes.
- Free disk space of about **5 times the mail you copy**: the originals, the `.eml` copies, the PDFs, and the two portfolios (about 3 times with `MAKE_EML_COPIES = False`).

## Install (about 2 minutes)

The macro is plain VBA that you copy and paste. There is no file to download or import.

1. **Allow macros** in Outlook: *File > Options > Trust Center > Trust Center Settings… > Macro Settings*, choose **Notifications for all macros**, click OK and **restart Outlook**. If that setting is greyed out, see [On a locked-down PC](#on-a-locked-down-pc).
2. **Copy the code.** Open [`OutlookEmailExtractor-VBA.txt`](OutlookEmailExtractor-VBA.txt) on GitHub and click the *Copy raw file* button (the two-squares icon above the code). Or click *Raw*, then press Ctrl+A and Ctrl+C. If GitHub is blocked where you work, see [On a locked-down PC](#on-a-locked-down-pc) for other ways to bring the text in.
3. In Outlook press **Alt+F11** to open the VBA editor.
4. Choose **Insert > Module**. A new, empty module opens.
5. Click inside it, press **Ctrl+A**, then **Ctrl+V**. Pressing Ctrl+A first replaces the `Option Explicit` line the editor may have added, so it is not there twice.
6. **Ctrl+S** to save, then close the VBA editor. If Outlook asks about macros next time it starts, choose *Enable Macros*.
7. Run **ExportEmailsToBackup** (Alt+F8). The first run in a backup folder starts with the setup check.

To check the paste, choose *Debug > Compile Project* in the VBA editor. Nothing should happen. If an error is shown, see the [FAQ](#faq).

**Updating to a new version:** open the same module, press Ctrl+A, paste the new code over it and save. Note your settings first if you changed any. Your backup stays as it is: run the macro and choose *Update as last time*. (A new version may write both portfolios again once, so that first run can take a little longer.)

**Coming from an earlier version** (a backup with the folders `Archive` and `Adobe Portfolios` and the file `EmailLog.xlsx`): that layout is different, so the macro asks you to choose a **new, empty backup folder**. The old backup is left exactly as it is; delete it once the new one is complete.

**Optional: add a button.** Go to *File > Options > Customize Ribbon*. Under *Choose commands from*, pick **Macros**. Add `ExportEmailsToBackup` to a new group.

## Use

| Macro (Alt+F8) | What it does |
|---|---|
| **ExportEmailsToBackup** | The one macro to run. The first time: choose a folder or a whole mailbox, whether to include the folders inside it, and the backup folder; the first run in a backup folder also checks this PC. Every later time: *Update as last time?* It archives what is new, makes emails again that had no PDF before (once Word is available), makes the missing `.eml` copies, and brings both portfolios up to date. |
| **CheckSetup** | Optional. Tests every part on this PC, makes sample PDFs, a sample `.eml` and sample portfolios with folders, and opens no email. The report goes to `Logs\SetupCheck.txt`. The first export does this by itself. |

- **Stop at any time** by closing the progress window. Everything archived so far is kept, and the next run carries on where it stopped. You are asked whether to bring the portfolios up to date with what was archived so far.
- **Archives and PST files:** open them in Outlook first (*File > Open & Export > Open Outlook Data File*).
- **Keep the backup private.** It holds your real email, so never put it in this repository or any public place.

### The progress window

A small window of its own opens while a run is going (it is a Word window, because an Outlook macro has no windows of its own). It shows:

- **which step** the run is at, and how much of it is done: *Step 2 of 5: Archiving the new emails – 34 of 120 done*;
- a **progress bar** with the **percentage** of that step;
- the **time left** for that step and when it should finish, worked out from the pace of the last few minutes. It appears after the first three emails, and gets better from there;
- **what it is doing right now** – *Making the email PDF* – when that started and how long it usually takes, with the email (date, sender, subject) and its Outlook folder;
- **until when all is well**: *OK until 6:46 PM*. If it is later than that and nothing in the window has changed, go and check: see [If it gets stuck](#if-it-gets-stuck). The time is worked out from how long such steps took so far: twice the longest one, but at least 2 minutes and at most 10 (more for big files). It is in the window's title as well, so you see it in the taskbar.

A step that took longer than usual is noted in `Logs\Events.log`, with its email.

**A small box that says *Publishing…*** may come up now and then. That is Word or Excel turning a file into a PDF: "publishing" is Microsoft's word for it. **Nothing is put online**; the PDF goes into your backup folder. Leave the box alone, it goes away by itself. Do not click *Cancel* in it, as that stops the PDF.

The five steps:

1. **Look for new emails.** Outlook is brought up to date, then every folder is compared with the backup, without opening an email. Emails you moved in Outlook since the last run are moved in the backup. From here on the program knows how much there is to do.
2. **Archive the new emails.** This is the long one.
3. **Update `Email Archive.pdf`.**
4. **Make the `.eml` copies.**
5. **Update `Email Archive (EML).pdf`.**

With `MAKE_EML_COPIES = False` there are only the first three. `SHOW_PROGRESS_WINDOW = False` runs without the window.

### If it gets stuck

While Word, Excel or PowerPoint works on a file, a macro can only wait for it, and the window cannot change: even a timer in it would stand still. That is why it says beforehand until when all is well. Most files take a second or two, and a big workbook can take minutes. But now and then Word never comes back from an email. If it is **past the time after *OK until*** and nothing in the window has changed:

1. **Look for a message** from Word, Excel or Outlook behind your other windows (Alt+Tab), and answer it. If it asks whether to trust, update or connect to something, choose **No**: the backup needs nothing from outside. The run then goes on.
2. **No message?** Press **Ctrl+Shift+Esc** for the Task Manager. Under *Background processes* (not under *Apps*: that one is the progress window), right-click **Microsoft Word** (or **Microsoft Excel**, if the window says it is working on a workbook) and choose **End task**. The run goes on by itself with the next step.
3. **Outlook itself does not react?** (While Word is stuck, Outlook may say that it *is waiting for another application to complete an OLE action*: click OK, and do step 2.) Close it, or simply **restart the PC**. Then run the macro again and choose *Yes* to *Update as last time?*

Nothing is lost either way. Everything archived before is kept, and the program knows which step it was stuck on, so it **goes around that step** and never waits for it again:

| It was stuck on… | What you get instead |
|---|---|
| an email's PDF | a simple PDF with the email's details and its text. The exact `.msg` copy, the `.eml` copy and the attachments are there as always. The email is marked *Partial*. |
| an attachment's PDF copy | the original attachment, without a PDF copy |
| reading the email in Outlook | it is tried once more; if Outlook gets stuck on it again, that one email is skipped, and the message at the end says so. See whether you can open it in Outlook. |

`Logs\Problems.log` names each of these emails. If Word gets stuck on three emails in a row, the cause is not the emails: the rest of that run makes simple PDFs, and the next run makes the full ones. Restart the PC before that run. If it goes on, check these two:

- **The default printer.** Word asks it how to lay out every page, and waits if it is switched off or out of reach. Make *Microsoft Print to PDF* the default: *Settings > Bluetooth & devices > Printers & scanners*, switch off *Let Windows manage my default printer*, click *Microsoft Print to PDF*, then *Set as default*. (You can change it back after the backup.)
- **Word itself.** Open it once by hand, and answer anything it asks (sign in, accept the licence, recover a document). Word cannot show those questions while the macro uses it unseen.

### Emails are missing

The message at the end of a run counts the emails: *Emails in the folders you chose: 615 – In the backup: 612*, and why the others are not. If you miss an email all the same, it is one of these:

- **The run had not finished.** The newest emails are not always first. Run the macro again: it carries on.
- **You used the test version.** It takes only the emails of the last 31 days (*Outside the age limits: …*).
- **It is in Junk Email**, where mail from outside your organisation often ends up. Junk Email is left out (*Folders left out: Junk Email (23)*); move the emails you want to another folder, or set `SKIP_JUNK_AND_SYSTEM_FOLDERS = False`. Mail your organisation holds in *quarantine* never reaches Outlook at all.
- **It is in another folder** than the ones you chose: rules often move mail from outside into folders of their own. Choose the whole mailbox (its name, at the top of the folder list) and *Yes* to the folders inside it.
- **It is in another mailbox**, such as an *Online Archive* or a shared mailbox. Run the macro once more for that one, with the same backup folder.
- **Outlook does not have it on this PC.** With Microsoft 365, Outlook often keeps only the last year (or less) on the PC, and no macro can see the rest: in Outlook the folder then ends with *Click here to view more on Microsoft Exchange*. To have all of it, choose *File > Account Settings > Account Settings*, double-click your account, move the slider **Download email for the past** to **All**, click *Next* and *Done*, and restart Outlook. Wait until the bar at the bottom says *All folders are up to date*, then run the macro again.
- **Outlook has not downloaded it yet**: only the header is there. The program waits for the whole email rather than archive a part of it, so a later run gets it. *Send / Receive > Download Preferences > Download Full Items* makes Outlook fetch whole emails at once.

**Is everything up to date before the backup starts?** Yes: each run starts with Outlook's *Send/Receive* and waits until no folder changes any more (3 minutes at most). If Outlook is offline, the program says so first.

### Moving emails in Outlook

You can reorganise Outlook after a backup. The next run finds the emails that are in another folder now and moves them in the backup as well: their files go to the folder of that name in `Email Files`, and both portfolios show them there. Each email stays in the backup once, and none is archived or converted again. This works for emails you move one by one or by the hundreds, and for folders you rename or move as a whole. The message at the end says how many moved, and `Logs\Events.log` has a line for each: *Moved, as in Outlook, from … to …*.

- **Back up the whole mailbox:** choose its name at the top of the folder list, and *Yes* to the folders inside it. A run only sees the folders you chose. An email you moved out of them stays where it was in the backup until a run looks into its new folder.
- **Emails you delete stay in the backup**, in the folder they were in. Emptying *Deleted Items* changes nothing either.
- **A copy is an email of its own.** If you copy an email to another folder, both are archived.
- **Moving to another mailbox, an Online Archive or a data file (`.pst`)** works too, as long as the old one is still open in Outlook. If it is closed, the macro cannot tell a moved email from a copy, so it archives the email again: better twice in the backup than not at all.
- **Close the files you have open** from the backup before a run. An email whose files are open in another program stays where it is until the next run.
- The text inside an email's PDF and `.eml` still names the Outlook folder it was archived from. They are not rewritten.
- Earlier versions of this macro archived a moved email a second time. Those second copies stay.

`FOLLOW_MOVED_EMAILS = False` turns this off: an email then stays in the folder it was archived from.

### What deleting does

| Where you delete | Effect |
|---|---|
| In Outlook | Nothing happens to the backup. |
| An email's files in `Email Files` (its `.msg`, `.eml`, `.pdf` and `[attachments]` folder) | It is taken out of the portfolios by the next run and is not archived again. Moving the files yourself, in Windows, counts as deleting them: move the email in Outlook instead, and [the next run moves its files](#moving-emails-in-outlook). |
| Inside a portfolio (Acrobat Standard/Pro) | Only that portfolio file changes. When new emails have to go into it, your version is kept as `… (your changes, <date>).pdf` and a new one is made. |
| `_System\Staging\_Failed`, `Logs`, `… (your changes, <date>).pdf` | Safe at any time when no run is going. |

## Settings

All settings are near the top of the code (Block 1), as `Private Const` lines. Open the VBA editor (Alt+F11), double-click the module you pasted the code into (*Module1* unless you renamed it), change a value, and save.

| Setting | Default | Meaning |
|---|---|---|
| `BACKUP_ROOT` | `""` | Fixed backup folder, e.g. `"D:\MailBackup"`. If empty, you are asked, and your choice is remembered. |
| `TIMESTAMP_FORMAT` | `"yyyy-mm-dd_hhmmss"` | The start of every file name |
| `ONLY_OLDER_THAN_DAYS` / `ONLY_NEWER_THAN_DAYS` | `0` / `0` | Email age limits (0 = off) |
| `CHECK_FOR_NEW_MAIL_FIRST` | `True` | Start each run with Outlook's *Send/Receive* and wait until no new mail comes in |
| `SKIP_JUNK_AND_SYSTEM_FOLDERS` / `SKIP_FOLDER_NAMES` | `True` / `""` | Folders to leave out, e.g. `"Newsletters\|Deleted Items"` |
| `FOLLOW_MOVED_EMAILS` | `True` | An email you move to another folder in Outlook moves in the backup too (see [Moving emails in Outlook](#moving-emails-in-outlook)) |
| `SKIP_INLINE_IMAGES` | `True` | Leave out logos and signature pictures that are part of the text. They still show in the PDF. |
| `CONVERT_ATTACHMENTS` / `MAX_CONVERT_MB` | `True` / `50` | Make searchable PDF copies of attachments, up to this size |
| `MAX_TEXT_CONVERT_MB` / `MAX_EXCEL_PAGES` | `2` / `1000` | Longer text and HTML files, and workbooks that would fill more pages, are kept as originals only |
| `CONVERT_LEGACY_OFFICE_TYPES` | `False` | Also convert `.doc .dot .rtf .xls .ppt .pps` (see [Security](#security-of-attachments)) |
| `BLOCK_REMOTE_CONTENT` | `True` | Never download anything from the internet |
| `FIT_WIDE_CONTENT` | `True` | Shrink pictures and tables that are wider than the page |
| `MAKE_PDF_A` / `TAGGED_PDF` | `False` / `False` | Archival PDF/A for the emails; accessibility tags (slower; search works either way) |
| `MIN_PDF_BYTES` | `2048` | Smaller PDFs are treated as broken (Block 5) |
| `MAX_ATTEMPTS` / `COOLDOWN_SECONDS` / `MAX_TRANSACTION_RUNS` | `3` / `2` / `3` | Retries per conversion, the wait between retries, and the number of failed runs before an email is skipped |
| `MAKE_EML_COPIES` | `True` | An `.eml` copy of every email in `Email Files`, and the second portfolio `Email Archive (EML).pdf` |
| `PORTFOLIO_ATTACHMENTS` | `"Both"` | Attachments in `Email Archive.pdf`: `"Both"` (the original and its PDF copy), `"Originals"` or `"PDF copies"`. `Email Files` always has both. |
| `PORTFOLIO_FOLDERS` | `True` | Folders inside the portfolio. `False` makes one flat list with an *Outlook folder* column. |
| `MAX_PORTFOLIO_MB` / `MAX_PORTFOLIO_FILES` | `1500` / `5000` | Beyond this, a portfolio goes on in a next part |
| `SET_FILE_DATES` | `True` | Each file's *Date modified* is the email's date |
| `SHOW_PROGRESS_WINDOW` | `True` | Show the progress window, which you close to stop |

## FAQ

**The macro setting is greyed out, or Outlook only allows signed macros.**
Sign the project yourself. It takes two minutes, needs no admin rights, and works with the usual company setting *Notifications for digitally signed macros, all other macros disabled*.

1. Run `SELFCERT.EXE` from the Office folder: usually `C:\Program Files\Microsoft Office\root\Office16\SELFCERT.EXE`, or the same under `C:\Program Files (x86)` for 32-bit Office, or `…\Microsoft Office\Office16\` for an older installation. Type any name, such as *Email backup*, and click OK.
2. In Outlook press Alt+F11, then choose *Tools > Digital Signature… > Choose…*, pick that certificate, click OK, and save (Ctrl+S).
3. Close and restart Outlook. When it asks about the signed macros, choose *Trust all documents from this publisher* if that is offered, otherwise *Enable Macros*. (With *Enable Macros* it asks again each time Outlook starts; that is all.)
4. If you later change a setting in the code, saving re-signs it, as long as the certificate is still on this PC.

If `SELFCERT.EXE` is missing, or the setting is *Disable all macros without notification*, only IT can allow macros.

**The VBA editor shows a compile error, or the macros are not listed in Alt+F8.**

- *"Duplicate declaration"* or *"Ambiguous name detected"*: the code was pasted twice, or into two modules. Keep one module, delete the others (right-click > *Remove Module…*), and paste once more with Ctrl+A first.
- `Option Explicit` is at the top twice: delete one, or press Ctrl+A in the module and paste again.
- Red lines further down: only part of the text was copied. Copy it again with *Copy raw file*.
- The macros must be in a *module* (Insert > Module), not in *ThisOutlookSession* or a class module.

**The setup check reports a problem.**
The report (`Logs\SetupCheck.txt`) says which part failed and why:

- **Word not working:** repair Office from *Settings > Apps*.
- **Excel or PowerPoint missing:** those attachments are kept as originals only.
- **Backup folder:** use a short local path outside OneDrive.

**Some emails are "Partial" or "OriginalOnly".**
`Logs\Problems.log` lists each problem with the email it belongs to; the *Status* column in the portfolio shows which emails are affected, and `_System\Staging\_Failed\…\FAILED.txt` keeps the parts that failed. Common causes:

- password-protected attachments;
- encrypted or rights-protected (IRM / sensitivity-label) mail;
- an email whose layout Word could not handle: its PDF shows only the text (see [If it gets stuck](#if-it-gets-stuck));
- old binary-format attachments (kept as originals, see [Security](#security-of-attachments));
- attachments removed by antivirus.

**An email failed 3 times and is skipped.**
`Logs\Problems.log` says why, and so does `FAILED.txt` in its folder `_System\Staging\txn_…`. Delete that folder to make the next run try again. The same goes for an email that Outlook itself got stuck on in 2 runs.

**A portfolio says "NOT updated" or "could not be written".**
It was open in Acrobat or Reader, which stops Windows from replacing it. Close it and run the macro again: only the portfolios are brought up to date, which is quick.

**"Its .eml copy could not be made".**
Outlook could not open that email's `.msg` copy, or could not save one of its attachments from it. The `.msg` copy and the PDF are not affected. The next run tries once more; an attachment that still cannot be saved is then left out of the `.eml` (the log says which). After two tries the email is not tried again, and it is left out of `Email Archive (EML).pdf`. An email that makes Outlook stop counts as a try too, so it cannot hold up the rest. A run in which no `.eml` copy at all can be made (a full disk, say) does not count. To have the emails tried again, delete `_System\EmlNotMade.txt`.

**Double-clicking an email in `Email Archive (EML).pdf` asks before opening it.**
Acrobat asks before it opens any file that is not a PDF. Choose to open it: the `.eml` opens in your mail program. Or right-click it, choose *Extract*, and open the saved file.

**I see "Email Archive (your changes, …).pdf".**
That is your own version of a portfolio file, saved in Acrobat, that had to be replaced because new emails went into it. Copy over anything you still need, then delete it.

**A portfolio shows no folders, or the files only.**
Use Adobe Acrobat or Acrobat Reader (desktop), *View > Portfolio > Details*; browsers and other PDF viewers do not show portfolios. If your Acrobat still shows no folders, set `PORTFOLIO_FOLDERS = False` in the settings: the next run then makes one flat list with an *Outlook folder* column.

**"This backup folder was made by an earlier version".**
See [Coming from an earlier version](#install-about-2-minutes): choose a new, empty folder for the backup.

**Pictures are missing from some emails.**
They are hosted on the internet, which is blocked on purpose. Set `BLOCK_REMOTE_CONTENT = False` to allow them; that is slower, and lets senders see the email was opened.

**"The index file cannot be written".**
Something has `_System\EmailIndex.tsv` open, such as Excel or a sync tool. The run stops so that nothing is copied twice. Close that program and run again.

**"Another run is using this backup folder right now".**
Another run, in Outlook on this PC or on another PC that uses the same backup, has not finished. Let it finish, then run the macro again. If no run is going any more, the lock (`_System\RUNNING.lock`) is replaced by itself. If the message keeps coming, a sync or backup program may be holding that file open.

**"The backup folder's path is too long".**
Choose a short backup folder, such as `D:\MailBackup`.

**I closed the progress window by mistake.**
No harm done. Run the export again and it carries on.

## Limitations

- Outlook is busy while a run is going, because emails are processed one at a time.
- It runs only on Windows with classic Outlook: the new Outlook, Outlook on the web and Mac Outlook have no VBA.
- An email archived as OriginalOnly (for example, in a run without Word) is made again, with its PDF, by the next run that has Word, once. If that fails too, its row in the index says *2nd attempt* and it is left as it is.
- A moved email often has a new ID in Outlook. It is recognised by its date and subject, and then by Outlook's own key or its message ID, which the backup notes for each email. An email that has neither of the two, or whose subject you also changed, is archived again as a new email after a move. So is one that an earlier version of this macro archived, if its `.msg` copy is gone or does not open.
- If the path of a moved email's files would be too long for Windows in its new folder, the files stay where they are in `Email Files`. The portfolios still show the email in its new folder.
- Only one run at a time can use a backup folder. A second one, on this PC or another, is told to wait, so a shared backup is never written by two runs at once.
- Very large Excel sheets give long PDFs. `MAX_CONVERT_MB` limits this.
- A file bigger than about 1.8 GB cannot go into a portfolio; it stays in `Email Files`, and the log says so.
- The portfolio names use the date part of the email's time on this PC, and *Sent* / *Received* as described [above](#the-portfolios). The addresses and *Sent Items* folders that make an email *Sent* are remembered in `_System\SentHints.txt`, so an email stays *Sent* after its account or data file is removed from Outlook, or after you move it to another folder. An email sent from an address that was never set up in this Outlook, and kept outside *Sent Items*, is named *Received*; so is a draft.
- Encrypted and rights-protected emails get no `.eml` copy. Their `.msg` copy keeps them.
- The files in `Email Files` keep their exact time-stamp names (`2019-03-14_091205 - Sender - Subject`); the `YYYY.MM.DD Received - Subject` names are those inside the portfolios.

## For developers

`tests/` runs the real VBA, without Outlook, in LibreOffice Basic's VBA-compatibility mode. This is a development aid only: the macro itself runs in Microsoft Outlook.

- **`test_portfolio.py`** checks that portfolios built by the PDF Portfolio writer (Block 8b) read correctly in qpdf, pypdf, poppler and PyMuPDF: every file byte for byte, the columns, the sorted name tree, and the folders (IDs, parents, siblings, and the `<ID>` in front of each file's name).
- **`test_end_to_end.py`** runs the whole macro, run after run, against stand-ins for Outlook (a mailbox with several folders and two stores), Word and the Windows components (`fake_outlook.py`, `EndToEndHarness.txt`), with a file system on a real folder. After every run it checks the whole backup from scratch: each email in the index exactly once and under the Outlook folder it is in now, its `.msg` byte for byte, its attachments, its PDF and its `.eml` (opened with Python's email package); nothing extra in `Email Files`; nothing left in staging; both portfolios holding exactly the right files with the right names; and the mailbox untouched. It then tries the hard cases: crashes at many points of a run (the folder is copied exactly as a crash leaves it, and the next run must repair it), stopping half-way, a portfolio open in Acrobat, attachments that cannot be saved, conversions that fail, `.eml` copies that cannot be made, mail added and files deleted between runs, emails and folders moved in Outlook between runs (keeping their IDs or getting new ones, copies, different emails that look the same, name clashes, files that are open elsewhere), a backup from an older version, a second mailbox, multi-part portfolios, folders whose quick table cannot be read, encrypted mail, an email that makes Outlook stop, and the setup check. By default it crashes the runs at about 70 chosen points; `E2E_CRASH_POINTS=200` tries more, and `E2E_CRASH_POINTS=all` crashes them at every one of their file operations (`all:1/3` … `all:3/3` split that into parts that can run side by side).
- **`test_eml.py`** checks the `.eml` writer against Python's email package with hundreds of random inputs: UTF-8 and base64 byte for byte, headers in any language, file names, dates with time zones, and whole emails with attachments and pictures.
- **`test_extractor_helpers.py`** loads all of `OutlookEmailExtractor-VBA.txt`, which proves it compiles, and runs 200+ checks of each block's Outlook-independent logic. That includes folder mirroring, path limits, CRC-32 against zlib, status rules, the conversion router, remote-content stripping, PDF checks, the event-log lines, the progress estimate, how the portfolio is split into parts, and the portfolio's names and folders.
- **`test_source_files.py`** checks that the code pastes cleanly and stays safe:
  - plain ASCII with CRLF line endings, and no `Attribute` lines, so it pastes as is;
  - one `Option Explicit`, no duplicate procedure names, and within the VBA editor's line limits;
  - none of the compile errors that Microsoft VBA reports but LibreOffice lets through: declarations after a procedure, duplicate names or labels, and *ByRef argument type mismatch* (`vba_static.py`);
  - the `READ-ONLY` markers are present, and no item is ever saved, moved, sent or written to;
  - no Win32 API call or non-Microsoft component is used, and the only macros are the two above;
  - the file stays small enough for GitHub to show it, with its *Copy raw file* button.

`OutlookEmailExtractor-TEST-last-month.txt` is made from the program by `tests/make_test_version.py`: run it after changing the program. `test_source_files.py` fails while it is out of date, and `test_end_to_end.py` checks that it archives only the last 31 days.

The test modules in `tests/*.txt` are for LibreOffice only; don't paste them into Outlook.

```
sudo apt install libreoffice-core libreoffice-script-provider-python python3-uno poppler-utils
pip install pikepdf pypdf pymupdf
cd OutlookEmailExtractor && python3 -m unittest discover -s tests -v
```

On Windows, run the **CheckSetup** macro: it is the end-to-end test of the Outlook, Word, Excel and PowerPoint parts on a real PC.

## Publishing your own copy

Everything a user needs is in this folder, and they need only one file of it: `OutlookEmailExtractor-VBA.txt`, copied and pasted as [above](#copy-and-paste-nothing-to-download). To share the macro, publish this folder on its own, as a public GitHub repository with these files at the top, so that nothing else you keep alongside it becomes public. Never add a backup or a log to it: they hold real email.

## License

[MIT](LICENSE)
