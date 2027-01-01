# Working with your email backup in Adobe tools

This guide covers what you can do with the backup that **Outlook Email Extractor** makes: browse it like an inbox, search it, sort it, preview emails, and organise or delete them, using Adobe Acrobat and the free Acrobat Reader (and, if you like, Adobe Bridge and Windows Search).

> Everything in the backup is a **copy**. Nothing you do in these tools changes Outlook.

Adobe moves menus around between versions. Recent versions of Acrobat, for example, put most commands under **Menu** (☰ at the top left) and **All tools**. If a command below isn't where the guide says, type its name into Acrobat's search box (*Find text or tools*) and it will show you.

The backup has three parts:

| | What it is | Use it to |
|---|---|---|
| **`Email Archive.pdf`** | an Adobe PDF Portfolio: every email as a PDF, each followed by its attachments, in folders named like your Outlook folders | browse, sort, preview and search your mail like an inbox |
| **`Email Archive (EML).pdf`** | a second portfolio: the same emails as `.eml` files, the standard email format, each with its attachments inside | open emails in Outlook or any other mail program; hand them on in a standard format |
| **`Email Files\`** | the originals: each email's exact Outlook copy (`.msg`), its `.eml` copy, its PDF, and its attachments with their searchable PDF copies, in the same folders as in Outlook | keep for legal purposes; index and search with Acrobat or Windows; open an email in Outlook |

In both portfolios every email is named by **the day it was received or sent, then its subject**: `2019.03.14 Received - Budget for Q2.pdf`, or `2019.03.15 Sent - Re Budget for Q2.pdf` for one you sent. So sorting by name lists the emails by day.

| Tool | Cost | Browse & sort | Preview | Search text | Organise | Delete |
|---|---|---|---|---|---|---|
| Adobe Acrobat Reader | free | ✔ | ✔ | ✔ | — | — |
| Adobe Acrobat Standard / Pro | paid | ✔ | ✔ | ✔ (Pro adds full-text indexes) | ✔ folders in the portfolio | ✔ in the portfolio |
| Adobe Bridge | free (Adobe account) | ✔ `Email Files` | ✔ | names & document info | ✔ labels, ratings, keywords, collections | ✔ files |

---

## 1. Browse your mail like an inbox: `Email Archive.pdf`

Open `Email Archive.pdf` in Acrobat or Reader (the desktop apps; web browsers cannot show portfolios). A very big archive goes on in `Email Archive - part 2.pdf`, `part 3` and so on, oldest emails first.

**The names.** Each email is named `<day> Received - <subject>` or `<day> Sent - <subject>`, for example `2019.03.14 Received - Budget for Q2.pdf`. An email counts as *Sent* when it is in a *Sent Items* folder or comes from one of your own addresses. Its attachments come right after it, named after it: `2019.03.14 Received - Budget for Q2 - Budget.xlsx`. Two emails with the same name in one folder (two replies on the same day, say) are told apart by ` (2)`.

**Folders.** The portfolio opens on its folders: your mailbox, and inside it *Inbox*, *Sent Items* and your own folders, exactly as in Outlook. Double-click a folder to open it; use the arrow or the folder path above the list to go back up. If you move emails to other folders in Outlook, they move here too the next time the macro runs.

**The list.** In a folder, every email is one row, followed by its attachments. The columns:

| Column | Contains |
|---|---|
| Date | when the email was received (sent, for Sent Items) |
| Received/Sent | which way it went |
| From | sender name |
| Subject | subject |
| To | recipients |
| Attachments | the names of its attachments (on the email's own row) |
| Type | *Email*, *Attachment*, *Attachment (PDF copy)*, or *Email (Outlook file)* when no PDF could be made |
| Status | *Success*, *Partial* (an attachment or PDF copy failed, or the PDF shows only the email's text) or *OriginalOnly* (no PDF of the email) |
| File name / Size | the file inside the portfolio |

Cc, the sender's address and the Outlook folder are also stored but hidden at first. In the details view you can show them from the column options; in most versions you right-click a column heading.

**Switch to the table view.** If you see tiles or cards rather than a table, choose *View > Portfolio > Details*. In newer versions this is under *Menu > View > Portfolio*.

**Sort.** Click a column heading. Click it again to reverse the order. The portfolio opens sorted newest first, with each email's attachments listed right under it. Sort by *File name* to list the emails day by day, each followed by its attachments; sort by *Received/Sent* to see everything you sent together.

**Preview.** Click an email once and it is shown in the preview area of the portfolio window. Double-click it, or right-click and choose *Open File*, to open it full size. You can then page through it, zoom, print it or save a copy.

**Attachments.** These are the rows under each email whose Type is *Attachment*.

- PDF attachments preview straight away.
- Word, Excel, PowerPoint, text and attached-email attachments also have an *Attachment (PDF copy)* row. That copy can be previewed and searched.
- To save an attachment somewhere else, right-click it and choose **Extract**. To open it in its own program, such as Excel or Word, double-click it.

**Search the whole portfolio.** Choose *Edit > Advanced Search* (**Shift+Ctrl+F**) and select *In the current PDF Portfolio*. Type a word or phrase, then click Search. The results list every email and PDF attachment that contains it, in every folder, with the matching text shown. Click a result to jump to it. Each email PDF starts with a header block (From, Sent, To, Cc, Subject, Attachments, Outlook folder), so typing a person's name or address finds what they sent and received, and typing a file name finds the emails it was attached to.

**Organise** (Acrobat Standard/Pro):

- *Create folder*: in the portfolio's file list, click the new-folder button, or right-click and choose *Create Folder*. Name the folder, for example *Project X*.
- *Move*: drag emails (and their attachments) into a folder.
- *Delete*: select one or more rows and press **Delete**, or right-click and choose *Delete File*.
- When you are done, **File > Save**.

> Your saved changes stay until new emails have to go into that portfolio file. The macro then makes a new one and keeps yours beside it as `Email Archive (your changes, <date>).pdf`, so nothing you did is lost. To remove an email for good, delete its files in `Email Files` instead (see section 4): the next run takes it out of the portfolios.

---

## 1b. The same emails as `.eml` files: `Email Archive (EML).pdf`

`Email Archive (EML).pdf` has the same folders, names and columns as `Email Archive.pdf`, but each email in it is an **`.eml` file**: the standard internet email format, with the sender, the recipients, the date, the subject, the text, the pictures and **every attachment inside it**.

- **Open an email:** double-click it. Acrobat asks before it opens a file that is not a PDF; allow it, and the email opens in your mail program (classic Outlook opens `.eml` files).
- **Save an email:** right-click it and choose **Extract**. The saved `.eml` can be opened, forwarded or handed on like any email file.
- **Sort and organise** as in section 1. Acrobat cannot preview or search inside `.eml` files: to read and search the text, use `Email Archive.pdf`, which has the same emails as PDFs.
- Each email's `.eml` is also in `Email Files`, beside its `.msg`.
- Encrypted and rights-protected emails are not in this portfolio: their `.msg` copy in `Email Files` keeps them as they are.

---

## 2. Search everything, across all the years

### In Acrobat or Reader: search the `Email Files` folder

Every email and every converted attachment is also a separate PDF in `Email Files`, in the same folders as in Outlook. Acrobat and Reader can search all of them at once:

1. Choose *Edit > Advanced Search* (**Shift+Ctrl+F**).
2. Under *Where would you like to search?*, choose **All PDF Documents in**, then *Browse for Location…*, and pick the backup's `Email Files` folder. To search one mailbox or folder, pick its subfolder instead.
3. Type what you are looking for and click **Search**.

Click **Use Advanced Search Options** for *Whole words only*, *Case-Sensitive*, *Proximity*, *Stemming* and Boolean queries (`invoice AND march`). The results window lists every matching file with the text around each hit. Click one to open the email at that spot.

### Instant search over many years (Acrobat Pro): a full-text index

Searching a folder reads every PDF each time, which is slow for tens of thousands of emails. Acrobat Pro can build an index once and then search it instantly.

1. Open the **Index** tool. In older versions it is *Tools > Index*; in newer ones look under *All tools*. Choose **Full Text Index with Catalog**, then **New Index**.
2. Give it a title, click *Add…* next to *Include These Directories*, and pick the backup's `Email Files` folder.
3. Click **Build** and save the `.pdx` file. A good place is the backup folder itself, for example `D:\MailBackup\Email search index.pdx`.
4. To search, open *Edit > Advanced Search*, click *Use Advanced Search Options*, set **Look In** to *Select Index…*, add your `.pdx`, and search.
5. After later backup runs, open the Index tool again, choose *Open Index* with your `.pdx`, and click **Rebuild** to add the new mail.

Acrobat Reader can also use an index that someone built with Acrobat Pro.

### Windows Search

Windows can index the backup too, so the search box in File Explorer and the Start menu finds your emails:

1. Open *Indexing Options* (type it in the Start menu), click **Modify**, and tick the backup folder, such as `D:\MailBackup`. (Folders in your user folder, such as *Documents*, are usually indexed already.)
2. Wait for the index to be built, then search in File Explorer inside `Email Files`.

Windows reads inside PDFs when Adobe Acrobat or Reader is installed, and inside Word, Excel and PowerPoint files. Because every email and attachment has a PDF beside it, the text is found even where Windows cannot read inside an Outlook `.msg` file. Windows can usually read inside the `.eml` copies too.

---

## 3. Browse `Email Files` with previews

- **Windows File Explorer:** turn on the preview pane (Alt+P) and click an email PDF to preview it. This needs Acrobat or Reader to be your default PDF app. File names start with the date and time, so sorting by *Name* is chronological, and each file's *Date modified* is the email's date.
- **Adobe Bridge** (free, from Creative Cloud) works well for flicking through thousands of emails:
  - In the *Folders* panel go to `Email Files`, then a mailbox and folder. Every email PDF appears as a thumbnail of its first page. *View > Show Items from Subfolders* shows a folder together with all its subfolders.
  - Click a file to see it in the *Preview* panel, where you can page through it. Press the **spacebar** for a full-screen preview.
  - *Edit > Find* (Ctrl+F) with **All Metadata** *contains* a name, address or word, and *Include All Subfolders*, finds emails by their document information: every email PDF carries its subject (Title), sender (Author), recipients (Subject), and its folder, categories and attachment names (Keywords).
  - Star ratings, colour labels, keywords and collections help you organise without moving anything.
- **Outlook:** double-click any `.msg` file to open the original message, with its attachments. An `.eml` file opens in Outlook or any other mail program.

---

## 4. Deleting and keeping things tidy

| You delete… | What happens |
|---|---|
| an email in **Outlook** | The backup keeps its copy. |
| an email's files in **`Email Files`** (its `.msg`, `.eml`, `.pdf` and its `[attachments]` folder) | The next run takes it out of both portfolios, and it is not archived again. |
| a row inside a **portfolio** (Acrobat Standard/Pro) | Only that portfolio file changes. When new emails have to go into it, your version is kept as `… (your changes, <date>).pdf` and a new one is made. |
| a `… (your changes, <date>).pdf` file | Safe, once you have copied over anything you still need. |

Keep the files in `Email Files` where the macro put them: the portfolios are made from them, and an email whose files were moved away counts as deleted. To have an email in another folder, move it in Outlook and run the macro: it moves the files itself. Leave the `_System` folder alone too: it is how the macro knows what is already archived.

---

## 5. Without any Adobe tool

- **Windows:** File Explorer's preview pane and Windows Search, as above.
- **Outlook:** every `.msg` in `Email Files` opens in Outlook as the original message.
- **Any mail program:** every `.eml` in `Email Files` opens in Outlook, Thunderbird, Apple Mail and the like.
- **A list of every email:** `_System\EmailIndex.tsv` is a tab-separated text file with one line per email: date, folder, sender, recipients, subject, attachments, status and the paths of its files. To look at it in Excel, **copy it somewhere else first** and open the copy; never save over the original, because the macro relies on it.
