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
paste the file into the Console). Drag it by its title. The panel's title shows its version - an
older favorite is the old panel: make it again from the new file.

The panel holds what only ECM has: ECM Case, Alert ID, Program, Customer Name, Customer Address
and Country. Everything else - the counterparties and their addresses, the customer's own address
in the transactions, its other addresses - the tool takes from the case's transaction file after
the export.

**Two clicks:**

1. **Read case** (or type the ECM ID and press **Enter**; on a case page it reads by itself) fills
   ECM Case, Velocity Alert ID, Customer Name, Customer Address, Country and Program. The customer
   name loses the reference code ECM puts at its end - last words of 5 or more characters mixing
   letters and digits (`Example Trading Co Ltd ZQ4B71K9X` -> `Example Trading Co Ltd`;
   `Studio 54` and `3M COMPANY` stay). Check the fields and change what you want.
2. **Import to tool** takes the panel as it is then (it reads first only if Read case wasn't
   pressed for this ID), saves the case's transaction file (Export Transactions on the Statistics
   page, the page's own dates) to Downloads as `<ECM ID>_<Velocity Alert ID>_<file name>`, then the
   case itself as `<ECM ID>_AMLTOOL.txt`; the case also goes on the clipboard the moment you click
   (so it gets there even when the browser holds back a download). **The open tool takes it in by
   itself** within about 5 seconds and comes to the front - no Ctrl+V; it waits there for the
   transaction file if that is still downloading. It fills Sheet1, makes the case folder
   (`<Desktop>\<ECM>\Transaction Files` and `\Pivot`), puts the file in Transaction Files
   (unzipped from a .zip), exports it as **EN Network** (no picker, no "complete" message), then
   fills from the exported transactions:
   - **Counterparties** by the tool's sampling rule: the top counterparty of each alert rule by
     dollar value, at most 5, topped up to 3 from the alerted transactions and then - when they
     have no more counterparties (one Amazon, say) - from the non-alerted ones by dollar value; all
     sorted by dollar value. Spellings of one name are one counterparty (`AMAZON.COM*MK1234`,
     `AMZN Mktp US*RT4X9`, `AMAZ`, `AMZON`, `ABA123456789-<hash>-AMAZON`...): amounts added, the
     biggest spelling written. Each counterparty's most frequent address goes in T, other ones in X:Z.
   - **Customer Address** (J14): the customer's own side of the transactions, the most frequent
     address - in place of ECM's, which is kept only when the transactions have none; the
     customer's other addresses go to X14:Z14.
   One summary box shows at the end. If Sheet1 holds another case, it asks first.
   - The tool must be open (it watches the download folders and the clipboard while it is: Module2
     `EcmWatchStart`, started when the workbook opens, by Ctrl+V and when a name is typed on Sheet1;
     a case sent more than 30 minutes ago is left alone; the same case is taken in once). Nothing
     after 15 seconds? In the tool press Alt+F8 > **EcmWatchStatus**: it starts the watcher and says
     where it looks and what it finds. Needs Module2 and Module9 from the beta-3.6-modules repo
     (2026-11-30 or later) - after importing them, compile, then close and reopen the tool.
   - The first time, the browser may ask to let the site download multiple files: allow it.
     **Copy to tool (Ctrl+V)** copies the same case for the tool's Ctrl+V, as a fallback.
   - When ECM does not hand the file over directly, Import clicks Export Transactions on the page
     out of sight, lets the page's own script run, and catches the form the click sends - so the
     file is still saved under the case's name. If that gets no file either, the click goes on by
     itself and the page stays open 3 minutes, so a slow export still finishes; that file keeps
     ECM's own name and the tool takes the newest download. The status line says which way it
     went. **Save again** (beside the file's name) saves the file again, for when the browser
     blocked the download; **Leave out** drops the file from the case.

**Copying from ECM:** while the panel is open, a copy (Ctrl+C) of the customer's name, address or
country on the ECM page goes into its field (worked out from the column header or field label;
the buttons under it move it or undo it). Copies of counterparties, phones, emails or other
addresses are not taken - the tool gets those from the transaction file. **Statistics** opens the
case's Statistics page over the current one. **Copy** beside a field copies just that field.
Values are cleaned: stray and non-breaking spaces, invisible characters and stray commas,
semicolons or bullets at the ends go; curly quotes become straight. Capitalising is left to Sheet1.

The case is kept for the tab (`sessionStorage`) until the tab closes; **Clear** starts it over. The
browser and Excel must be on the same machine (the same VDI session, or both on the laptop): the
tool reads the case and the file from that machine's Downloads folder.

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
