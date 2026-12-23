# Submission Logger

**English** · [简体中文图文手册](README.zh-CN.md) · [Download the current version (ZIP)](https://github.com/Enoogo/submission-logger/archive/refs/heads/main.zip)

Track each paper on one row, even when it goes to more than one journal. Each submission has its own dated history, including milestones such as **With Editor** and **Under Review**. Click a card to edit its details, or press **Ctrl + F** to find a title, journal or status. Changes save to a local JSON file.

![Monthly timeline showing four manuscripts, six submissions and an accepted paper selected](Picture/01-overview.png)

Read **#1** from left to right. The author submitted the paper on January 6 and received a rejection on February 9. The second submission went out on March 12, reached **With Editor** on April 6 and was accepted on May 18. The five cards represent two submissions. All screenshots use sample data.

[Get started](#start-on-windows) · [Search](#find-a-submission) · [Save and undo](#autosave-and-undo) · [Record a submission](#record-a-submission) · [Add a status](#add-a-status) · [Keyboard shortcuts](#navigate-the-timeline) · [JSON format](#json-format)

## Start on Windows

1. Install Python 3.11 or later with Tcl/Tk. The standard library covers everything except Excel export.
2. Extract the ZIP into a writable folder. If you already have a submission log, place it beside [submission-logger.pyw](submission-logger.pyw).
3. Double-click the script. The app opens the **most recently modified** JSON file in that folder. Check the path in the title bar. You can drop a different JSON file onto the window or right-click and choose **Open log**.
4. If the folder contains no logs, start typing in the empty editor. The first valid edit creates a timestamped `submissions-….json` file beside the script. Opening and closing an untouched window creates no log.

To switch the interface to Chinese, press **Ctrl + ,**, select **简体中文** under **Language**, and click **Save** in Settings.

If double-clicking does nothing, run these commands in PowerShell from the script folder. Close the Tk test window before running the second command.

```powershell
python -m tkinter
python .\submission-logger.pyw
```

## Find a submission

Press **Ctrl + F** and start typing in the upper right. The timeline scrolls to the first match and the editor shows its details. Press **Enter** for the next result, **Shift + Enter** for the previous one, or **Esc** to close the search box and keep your selection.

![Searching for walking selects the second of two submissions on row 1](Picture/12-find.png)

Both titles on row **#1** contain `walking`. The counter shows **2 / 2** because the March submission is selected. Each submission counts once, even if it also has a decision card.

| To find | Try typing |
| --- | --- |
| A manuscript or journal | `#1`, `walking` or `Urban Ecology` |
| A decision | `Rejected`, `Accepted` or a date such as `2026-02-09` |
| A progress update | `With Editor` or a status name you entered |
| A portal or custom field | A domain, field name, tracking number or editor's name |

Search ignores case. Pressing **Ctrl + F** again selects your query so you can replace it.

## Autosave and undo

**The background shows the event. The outline shows whether your edits have been saved.** Here the same rejection card keeps its pink background while the author edits the title.

| Red outline · Edits pending | Green outline · No pending edits |
| --- | --- |
| ![Red outline around the February rejection during an edit](Picture/14-unsaved-en.png) | ![Green outline around the same rejection after saving](Picture/15-saved-en.png) |

The app saves after about **one second** without typing. Press **Ctrl + S** to save immediately. Switching cards, opening a different log or closing the window also saves pending changes first. Selecting a blank cell leaves the outline green until you type.

- **Ctrl + Z** in the editor or timeline cancels pending input first. With no pending edits, it reverses the latest saved change in the open log, including a deletion or decision. Each undo updates the file immediately. Undo history survives a restart.
- **Settings → Undo steps** controls how many saved changes to keep per log. The default is **50**. Choose 0–1000 and click **Save**. Lowering the limit trims older steps across logs. Zero disables saved history.
- **Clear all undo history** removes every log's undo steps for this Windows user after confirmation. It takes effect immediately, even if you then cancel Settings. The submission files stay unchanged.

If the outline stays red, press **Ctrl + S** to see the error. Check the dates, URL, custom field names and file permissions. The app keeps your input in place until you fix the problem or undo the pending edits.

<details>
<summary>View undo limits and language settings</summary>

![Settings with the undo limit set to 50 and a button to clear all history](Picture/02-settings.png)

</details>

## Record a submission

Press **Ctrl + N** or click a blank cell in the **+** row. The editor suggests the next numeric ID and today's date, even if you clicked a past month. For an older submission, change **Submitted** to the actual date, such as `2026-03-12`.

![New submission with ID 5 and the journal field focused](Picture/03-new-en.png)

Enter the journal and title. An optional URL must begin with `https://` or `http://`. The pointer changes to a hand over a link. Click to edit the address or **Ctrl + click** to open it in your default browser.

### Send the same paper to another journal

Click the **blank cell at the far right of the paper's row**. The editor keeps the manuscript ID and gives you empty fields for the new journal, title and link. Enter the actual submission date. The card will appear in that period, even if you clicked a different column.

![Selecting the last blank cell on row 4 starts another submission with ID 4](Picture/18-parallel-en.png)

You can use this for a resubmission or for parallel submissions where permitted. Each journal has an independent history. To update an existing submission, select one of its cards.

## Add a status

1. Select a card and check the journal and submission date in the editor.
2. In the purple **Status** row below the URL, type `With Editor`. Press **Enter** to move to **Status date** and enter `2026-04-06`.
3. Press **Enter** again to move to the next blank row. Add `Under Review` and its date, or leave the entire row empty.

![The editor shows With Editor on April 6, Under Review on April 20 and an empty status row](Picture/17-progress-en.png)

Each update creates a purple card. You can enter your own names and repeat them on different dates. Select a purple card to highlight the corresponding row, then edit either field or click **Remove**. Drag the divider upward to see more rows.

The app sorts statuses by date. Both fields are required once you start a row. A date before submission or a half-filled row keeps the outline red. Press **Ctrl + S** to see the error. Use the dedicated date fields at the top for submission, rejection and acceptance.

## Record a decision

Select the blue submission card. Check the box beside the red **Rejection date** or green **Acceptance date**, then confirm the date. You can also type directly into either date field. Each submission can have one decision, dated on or after submission.

![Acceptance date dialog with an editable date](Picture/09-date.png)

Click a card and press **Delete** or **Backspace** to remove it. Deleting a red, green or purple card removes only that event. Deleting a blue card removes that submission and all of its statuses. Other submissions on the same row stay intact. In a text box, these keys edit text.

## Add fields

Use the **Field** and **Value** row below the status rows for details such as a tracking number or editor's name. These details stay in the editor. A blank row appears as you type. Press **Enter** to move to the value, then **Enter** again to move to the next name.

Use unique names. A name such as *Editor* is available on other submissions without copying the value. Click **Remove** to drop the field from the current submission. Drag the horizontal divider upward to see more rows.

![Editor with Manuscript No. and Editor fields and a blank row underneath](Picture/04-fields-en.png)

## Navigate the timeline

Click the view name in the upper left to cycle through **Monthly**, **Daily**, and **Yearly**. Click the year to toggle the year-month display. Right-click the date header to show empty columns, then enable **Compact empty columns** to narrow gaps.

The last column always shows the period after the latest event, including custom statuses. If the latest event is May 20, 2026, the blank column shows May 21 in Daily, June in Monthly and 2027 in Yearly. Hiding or compacting gaps leaves that column available. A new log starts with the current period and the next one.

![Daily view with quiet days compressed between submissions](Picture/06-daily-en.png)

| Shortcut | Action |
| --- | --- |
| Ctrl + F | Open search or select the current query |
| Enter / Shift + Enter in search | Go to the next / previous match |
| Esc | Close search and keep the selected card |
| Ctrl + Z | Undo pending input or the last saved change |
| Ctrl + N | Start a submission |
| Ctrl + S | Write pending changes immediately |
| Ctrl + , | Open settings |
| Ctrl + click on URL | Open the link |
| Enter in a status or field | Move from name to date or value, then to the next row |
| Ctrl or Shift + mouse wheel | Scroll horizontally |
| Shift + drag a row or column divider | Resize all rows or columns |
| F5 | Reload the log and reset row heights and column widths |

## Export to Excel

Install the optional dependency in the same Python environment as the viewer.

```powershell
python -m pip install openpyxl
```

Choose a timeline view, right-click, and select **Export to Excel**. The workbook includes all dated statuses, the trailing blank column, titles in comments and submission links. Review the links and comments before sharing. Custom fields stay in the JSON log.

## JSON format

Each object represents one submission. Keep the same `id` for the same manuscript. The `status` array contains one `submitted` entry, any number of custom updates and at most one decision, either `accepted` or `rejected`. Each entry has a `name` and a `date` in `YYYY-MM-DD` format. All other fields hold text.

```json
[
  {
    "id": "1",
    "journal": "Journal of Urban Ecology",
    "title": "Tree cover and summer walking routes",
    "url": "https://example.org/portal",
    "status": [
      {"name": "submitted", "date": "2026-03-12"},
      {"name": "With Editor", "date": "2026-04-06"},
      {"name": "accepted", "date": "2026-05-18"}
    ],
    "Manuscript No.": "JUE-2026-0312",
    "Editor": "A. Chen"
  }
]
```

**Upgrading an older log** — Keep a backup before the first edit. Opening a log for viewing leaves the file untouched. The next write converts the old top-level `date`, `rejection_date` and `acceptance_date` fields into status entries throughout the log. The older aliases `拒稿日期` and `录用日期` work too. The app reports conflicting dates before loading the file.

Built-in keys use English in both interface languages. Custom field names and custom statuses can use any language. If a legacy custom text field is named `status`, rename it before importing the file.

## Files, backups and conflicts

- Keep your JSON log for migration and make periodic copies in a separate folder. This version uses undo history in place of rewriting a full `.json.bak` on every save. Existing backups are left alone.
- Preferences and undo history live in `%APPDATA%\SubmissionViewer\settings.json` and `%APPDATA%\SubmissionViewer\undo.sqlite3`. History can contain earlier record details. It follows the local file path and is independent of the window memory setting.
- Renaming or moving a log starts a separate history. If another app changes the file, the viewer blocks conflicting writes. Copy your pending text elsewhere, press **Ctrl + Z** to cancel those edits, then **F5** to reload. Old steps that no longer match the file are discarded.
