# VDI Download Recorder (demo)

Two tools. Run both inside the VDI, then send back the output so the download macro can be built.

## 1. env-check.ps1 - what the VDI allows

```
powershell -ExecutionPolicy Bypass -File env-check.ps1 -Url "https://your-site/reports"
```

If scripts are blocked, open PowerShell and paste the file contents in.
It writes `vdi-env-report.txt` to your Desktop. It covers tools present (Power Automate,
AutoHotkey, curl), the execution policy, whether DevTools is blocked, and whether the site
opens with your Windows login without a separate sign-in.

## 2. recorder.js - record the clicks

Pick one way to start it:

- **Bookmarklet:** create a new favorite in Edge, name it `Record`, and paste the whole
  contents of `bookmarklet.txt` as the URL. Open the site and click the favorite.
- **Console:** press F12, open Console, paste `recorder.js`, press Enter.

A red "REC" box appears at the bottom right. Do the download steps the way you normally
would. Use **Note** to explain anything the recorder cannot see, such as "waited 30s".

- Alert pages that open in a new tab start recording by themselves, and keep recording
  when they reload. Only the first tab needs the recorder pasted in.
- If the first tab itself fully reloads, start the recorder again there. The steps so far are kept.
- When finished, click **Save** (saves `recording.json`) or **Copy**.

What gets recorded: page URLs, link and button text, field names, dropdown choices, and
download links on each page. Typed text and passwords are never recorded.

Before sharing the recording, check it for internal URLs or names you do not want to
send outside the company.

If the site sends you to a separate sign-in page on another domain, the recorder treats it
as a separate site. Add a Note such as "SSO login here" instead of recording it.

## 3. ecm-export.js - export transactions for many alerts

Built from the recording. It has two buttons.

**Export transactions** - for each alert (ECM) ID it:

1. Opens the alert's **Requirements** page and reads Customer Name, Customer Internal ID,
   Velocity Alert ID, the address (Street Address, City, State, Zip Code, Country) and the
   permanent address.
2. Opens the **Statistics** page, runs **Export Transactions**, and saves the file to Downloads
   as `<ECM ID>_<Velocity Alert ID>_<file name>`.

At the end it saves `ECM_Alert_Info_<date>_<time>.csv` to Downloads with one row per alert:
ECM ID, Velocity Alert ID, Customer Name, Customer Internal ID, Address (combined), Street, City,
State, Zip Code, Country, Permanent Address (combined), Transaction File, Result.
**Copy for Excel** copies the same table, ready to paste into a sheet.

**Get narratives** - for each alert it reads the Velocity Alert ID, Customer Name, **Alert Analyst
Decision** and **Alert Narrative** (Alert Disposition tab of the Requirements page), with no
export: from the page as the server sends it, or, when the narrative isn't in it, from the page
loaded in a hidden frame with the Alert Disposition tab opened.

At the end it saves `ECM_Narratives_<date>_<time>.xlsx`, one row per alert in the order the IDs
were given: #, ECM ID, Velocity Alert ID, Customer Name, Alert Analyst Decision, Narrative, Result.
The header row is frozen and filtered; the narrative keeps its line breaks, wrapped in a wide
column. A narrative longer than Excel's 32,767-character cell limit continues in "Narrative
(continued)" columns, split at the last space before the limit; those columns appear only when
needed. Result says OK, "OK, split into N cells", "no narrative found" or the error.

`ecm-narrative-probe.js` (and its bookmarklet) lists where a page keeps the narrative, by field
names and lengths only. It was used to build Get narratives.

1. Log in to ECM in Edge and open the Dashboard.
2. Start it: Ctrl+Shift+J, paste `ecm-export.js`, Enter. Or add `ecm-export-bookmarklet.txt`
   as a favorite named `Export` and click it.
3. The box is pre-filled with the alert IDs from My Case Queue. Edit the list, or paste your
   own IDs (one per line, or separated by commas).
4. Press **Export transactions** or **Get narratives**. Each alert shows OK or the reason it failed.
   **Alerts at a time** sets how many are worked on together (1, 2, 3, 5 or 10). Get narratives
   uses the number picked; Export transactions uses 3 at most, since each export loads a full page.
   More is faster but puts more load on ECM.

The line above the log shows progress: how many are done, how many failed and about how long is
left. While a run is going, Edge asks before the tab is closed or reloaded.

When a run stops (Stop, or the ECM session expires), the alerts not done or failed are put back in
the box: log in again in a new tab if needed, keep this tab open, and press the same button again.

**Long lists of narratives:** with more than 250 IDs, Get narratives also saves
`ECM_Narratives_<date>_<time>_backup<N>.xlsx` after every 250 alerts, so a closed tab loses at most
250. At the end it saves one `ECM_Narratives_<date>_<time>.xlsx` with the whole list, including
alerts read by an earlier run of the same list that was stopped. The backup files can then be
deleted. Press **Clear** to start a new list.

**Merge narrative files** joins ECM_Narratives files into one `ECM_Narratives_Merged_<date>_<time>.xlsx`,
for when a run was cut off (the tab closed, the VDI restarted) and the backups are all that is left:
pick all of them, backups and finished files from any runs. Each alert appears once - a narrative
read beats "no narrative found", which beats an error, otherwise the later file wins. Files Excel
has saved can be picked too. Paste the full ID list in the box first: the merged file then follows
its order, and the IDs in no file (or failed) are put in the box, ready for Get narratives; merge
again with the new file added.

Each alert's Statistics page is loaded in a hidden frame (not a pop-up, so nothing is
blocked). The export is requested from that page so the file can be named with the alert ID.
If that gets no file, the tool clicks the real Export button instead, and that file keeps
ECM's original name.

The first time, Edge may ask to allow this site to download multiple files. Choose **Allow**.
If the session expires, it stops and asks you to log in again.

## 4. ecm-to-tool.js - one case into the AML tool

A floating panel on an ECM case page (a favorite made from `ecm-to-tool-bookmarklet.txt`, or
paste the file into the Console). Drag it by its title. The panel's title shows its version - a
favorite made before 2026-11-28 is the old panel: make it again from the new file.

**Two clicks:**

1. **Read case** (or type the ECM ID and press **Enter**; on a case page it reads by itself) fills
   ECM Case, Velocity Alert ID, Customer Name, Customer Address, Country and Program, and - when no
   counterparties are in the panel yet - picks counterparties 1-5 from the Statistics report (see
   Pick from Statistics). Check everything and change what you want: type, or copy from ECM.
2. **Import to tool** takes the panel as it is then (it reads first only if Read case wasn't
   pressed for this ID), saves the case's transaction file (Export Transactions on the Statistics
   page, the page's own dates) to Downloads as `<ECM ID>_<Velocity Alert ID>_<file name>`, then the
   case itself as `<ECM ID>_AMLTOOL.txt`; the case also goes on the clipboard the moment you click
   (so it gets there even when the browser holds back a download). **The open tool takes it in by
   itself** within about 5 seconds and comes to the front - no Ctrl+V; it waits there for the
   transaction file if that is still downloading. It fills Sheet1, makes the case folder (`<Desktop>\<ECM>\Transaction Files`
   and `\Pivot`), puts the file in Transaction Files (unzipped from a .zip), exports it as **EN
   Network** (no picker, no "complete" message), then fills from the exported transactions: the
   counterparties if Sheet1 has none (the panel's are used when it sent some), each counterparty's
   most frequent address in T and its other addresses in X:Z, and the customer's other addresses
   (X14:Z14). One summary box shows at the end - when the panel sent counterparties, it also lists
   any the export's sampling rule would pick that Sheet1 doesn't have. If Sheet1 holds another
   case, it asks first.
   - The tool must be open (it watches the download folders and the clipboard while it is: Module2
     `EcmWatchStart`, started when the workbook opens, by Ctrl+V and when a name is typed on Sheet1;
     a case sent more than 30 minutes ago is left alone; the same case is taken in once). Nothing
     after 15 seconds? In the tool press Alt+F8 > **EcmWatchStatus**: it starts the watcher and says
     where it looks and what it finds. Needs Module2 and Module9 from the beta-3.6-modules repo
     (2026-11-29 or later) - after importing them, compile, then close and reopen the tool.
   - The first time, the browser may ask to let the site download multiple files: allow it.
     Nothing after 15 seconds? **Copy to tool (Ctrl+V)** copies the same case for the tool's
     Ctrl+V.
   - When ECM does not hand the file over directly, Import clicks Export Transactions on the page
     out of sight, lets the page's own script run, and catches the form the click sends - so the
     file is still saved under the case's name. If that gets no file either, the click goes on by
     itself and the page stays open 3 minutes, so a slow export still finishes; that file keeps
     ECM's own name and the tool takes the newest download. The status line says which way
     it went. **Save again** (beside the file's name) saves the file again, for when the browser
     blocked the download; **Leave out** drops the file from the case.

**Counterparties:**

- **Pick from Statistics** (Read case does it on an empty panel) fills CP 1-5 from the Statistics
  report's counterparty summary by the tool's sampling rule: the top counterparty of each Alert
  Information group by debit + credit value, at most 5, topped up to 3, sorted by dollar value.
  The report lists the alerted transactions only: when they have fewer than 3 counterparties (one
  Amazon, say), the panel says so and the tool adds the top non-alerted ones by dollar value after
  the export, then sorts the three by dollar value.
- **Spellings of one name are one counterparty** - `AMAZON.COM*MK1234`, `AMZN Mktp US*RT4X9`,
  `AMAZ`, `AMAZO`, `AMZON`, `Amazon.QXZKWPRTB`, `AMAZON MKTPL` - for every name, not just Amazon:
  their amounts are added, the name used is the spelling with the most, and the list says what
  else it was written as ("also as ..."). Two names are spellings of one when they start with the
  same letter and the shorter (4 or more letters) begins the longer, or, vowels left out, one
  begins the other (AMZN = AMAZON). JOHN SMITH and JOAN SMITH, WALMART and WALGREENS stay apart. The
  tool's own picking after the export uses the same rule.
- **Reference codes around a name** (`AMAZON MKTPL*2K4L39RT2`, `Amazon.QXZKWPRTB`, `THE HOME DEPOT
  #0816`, `ABA123456789-9F3E7A1B...5D2C-AMAZON`): the name comes in without them - after the first
  word, a word with a digit; a letters-only code straight after a `*`, `#` or `.` (6 or more
  capitals that read like no word: 5 consonants in a row or hardly any vowels); codes joined to the
  name with hyphens (a bank routing number such as `ABA123456789`, a long hash); and a first word
  that is a number code (6+ characters, 3+ digits). A box under the panel shows each one, to change
  it or press **Keep code**. `Amazon.com`, `WAL-MART`, `7-ELEVEN` and `PAYPAL *JOHNSMITH` stay as
  they are. A code still on a
  counterparty name (one typed in, too) is taken off when the case is sent, unless Keep code was
  pressed for it.

**Copying from ECM:**

- While the panel is open, anything copied (Ctrl+C) on the ECM page goes into its field, picked
  from the column header or field label it was copied from: Beneficiary / Originator /
  Counterparty columns become counterparties (and their address columns their addresses), phone
  and email fields go to Phone and Email, an address to Customer Address or Other address 1-3.
  Amounts, dates, counts, IDs, alert and transaction-code columns, first / last / middle names,
  party types and Party Name / Address 1-3 are left out. A spelling of a counterparty already in
  the panel is not added again. Each copy shows where it went, with buttons to move it to another
  field or undo it.
- **Rows of transactions** (the Statistics page's View Velocity Alerted Transaction Details, or any
  table with Beneficiary and Originator columns): in each row one side is the customer - the side
  with the customer's name, else by Dr Cr (DR: the Originator, CR: the Beneficiary). The other side
  is the counterparty: its name and address (with its country) go to a counterparty, and another
  address of it goes to that counterparty's **other** addresses (Sheet1 X:Z on its row). The
  customer's side gives the customer's other addresses when they differ from Customer Address.
  Addresses that are only a country, or the same as one already there (case, punctuation, the
  country at the end, a missing zip ignored), are left out. Up to 500 rows at once; when
  counterparties are already chosen, a copy of several rows only gives them their addresses -
  other names are listed, not added (copy a row alone to add its counterparty).
- **Statistics** opens the case's Statistics page over the current one, to copy from.
- **Cleaning:** every value loses stray and non-breaking spaces, invisible characters and stray
  commas, semicolons or bullets at its ends; curly quotes become straight; emails lose `mailto:`
  and spaces and become lower case; phones keep only digits and `+ - ( ) . x`. Capitalising is
  left to Sheet1.
- **Copy to tool (Ctrl+V)** copies the case on one line for the tool's Ctrl+V (click any cell in
  the tool, not inside a cell's text): J9, J10, J13, J14, the country's ISO Code 2 in L27, Program
  Name in J7 (matched to Program_Library), Phone AA14, Email AB14, other addresses X14:Z14, and
  counterparties 1-5 in J18:J22 with addresses in T18:T22 and other addresses in X:Z. After
  Import to tool it carries the transaction file too, so Ctrl+V does the whole import.
- **Copy** beside a field copies just that field.
- The case is kept for the tab (`sessionStorage`) until the tab closes; **Clear** starts it over.

The browser and Excel must be on the same machine (the same VDI session, or both on the laptop):
the tool reads the case and the file from that machine's Downloads folder.

## 5. ecm-page-map.js - where everything is on a case's pages

Run on an ECM case page (favorite from `ecm-page-map-bookmarklet.txt`) and pick:

- **This page** - maps the page you are on, as it is on screen. Open the page first (for example
  the Statistics page with its grid showing), then run it.
- **All case pages** - opens Requirements, Customer Info, Statistics, Research and Entity
  Relations (and any other case page linked from the current one) one after another in a hidden
  frame. A page still loading after 90 seconds is mapped as far as it had got.

For each page it lists every labelled field (label, element id, kind of box, kind and length of
value), every table or grid (heading, column headers, rows, and per column the kinds of values and
how many are filled), the tabs and the export buttons. Hidden menus and pop-ups come last, marked
"(hidden)". Values are never shown; runs of 5 or more digits show as #. Wait for "Done." before
copying the report. Its report decides what ECM to Tool should pick up next.
