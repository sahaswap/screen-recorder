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
paste the file into the Console). The ECM ID comes from the page's address; on other pages type
it and press **Read**. Drag it by its title.

- **Read** fills ECM Case, Velocity Alert ID, Customer Name, Customer Address, Country and
  Program (description and name), with the same readers as `ecm-export.js`.
- **Full case** does Read, then saves the case's transaction file (Export Transactions on the
  Statistics page, as in `ecm-export.js`) to Downloads as `<ECM ID>_<Velocity Alert ID>_<file name>`,
  and copies the case with that file's name (a line under the ID shows it; **Leave out** drops it).
  The tool's Ctrl+V then fills Sheet1, makes the case folder (`<Desktop>\<ECM>\Transaction Files`
  and `\Pivot`), puts the file in Transaction Files (unzipped when it is a .zip), runs **Export Trx
  File** (pick the export type as usual) and afterwards fills from the exported transactions: the
  counterparties, if none are on Sheet1 yet, by the tool's counterparty sampling rule, each one's
  most frequent address in T and its other addresses in X:Z, and the customer's other addresses
  (X14:Z14). It ends with a summary of what it did. Needs Module2 from the beta-3.6-modules repo
  (2026-11-27 or later). If the browser refuses to copy at the end of the run (it copies only
  straight after a click), **Copy to tool** turns yellow: click it.
- **Pick from Statistics** fills CP 1-5 from the Statistics report's counterparty summary by the
  same sampling rule (the top counterparty of each Alert Information group by debit + credit
  value, at most 5, topped up to 3, names that differ only in reference codes counted as one).
- **Copy and it is taken in:** while the panel is open, anything copied (Ctrl+C) on the ECM page
  goes into its field, picked from the column header or field label it was copied from:
  Beneficiary / Originator / Counterparty columns become counterparties 1-5 (and their address
  columns their addresses), phone and email fields go to Phone and Email, an address to Customer
  Address or Other address 1-3. Amounts, dates, counts, IDs, alert and transaction-code columns,
  first / last / middle names, party types and Party Name / Address 1-3 are left out. A column of
  names fills the next free counterparties. Each copy shows where it went, with buttons to move it
  to another field or undo it.
- **Rows of transactions** (the Statistics page's View Velocity Alerted Transaction Details, or any
  table with Beneficiary and Originator columns): in each row one side is the customer - the side
  with the customer's name, else by Dr Cr (DR: the Originator, CR: the Beneficiary). The other side
  is the counterparty: its name and address (with its country) go to a counterparty; a name already
  there is not added again, and another address of it goes to that counterparty's **other**
  addresses (Sheet1 X:Z on its row). The customer's side gives the customer's other addresses when
  they differ from Customer Address. Addresses that are only a country, or the same as one already
  there (case, punctuation, the country at the end, a missing zip ignored), are left out. Up to 500
  rows can be copied at once. When counterparties are already chosen (Pick from Statistics, or
  typed), a copy of several rows only gives those counterparties their addresses - other names are
  listed, not added (copy a row alone to add its counterparty).
- **Statistics** opens the case's Statistics page over the current one, to copy counterparties
  from without leaving the page.
- **Cleaning:** every value loses stray and non-breaking spaces, invisible characters and stray
  commas, semicolons or bullets at its ends; curly quotes become straight; emails lose `mailto:`
  and spaces and become lower case; phones keep only digits and `+ - ( ) . x`. Capitalising is
  left to Sheet1.
- **Copy to tool** copies the case on one line. In Excel, click any cell in the tool (not inside
  a cell's text) and press **Ctrl+V**: the tool's Ctrl+V (Module2 `OsddPaste`) fills Sheet1 -
  J9, J10, J13, J14, the country's ISO Code 2 in L27 (Sheet1 fills the country, ISO Code 3 and
  the risk), Program Name in J7 (matched to Program_Library), Phone AA14, Email AB14, other
  addresses X14:Z14, and counterparties 1-5 in J18:J22 with addresses in T18:T22. If Sheet1
  holds another case it asks first, then clears what Reset clears. A blank field is left alone.
- **Copy** beside a field copies just that field, which works with no change to the tool.
- The case is kept for the tab (`sessionStorage`) until the tab closes; **Clear** starts it over.

Browsers can't write into Excel themselves; the clipboard is the bridge, so Chrome and Excel
must share one (the same VDI session, or both on the laptop).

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
