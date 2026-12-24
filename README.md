# Submission Logger

**English** · [简体中文图文手册](README.zh-CN.md) · [Download the current version (ZIP)](https://github.com/Enoogo/submission-logger/archive/refs/heads/main.zip)

Track each paper on one row, even when it goes to more than one journal. Each submission has its own dated history, including milestones such as **With Editor** and **Under Review**. Click a card to edit its details, or press **Ctrl + F** to find a title, journal or status. Press **Ctrl + S** to save all edits to your local JSON file. Autosave is off by default.

![Monthly timeline showing four manuscripts, with two April events side by side on row 4 and the corresponding status rows below](Picture/01-overview.png)

Read **#1** from left to right. The author submitted the paper on January 6 and received a rejection on February 9. The second submission went out on March 12, reached **With Editor** on April 6 and was accepted on May 18. The five cards represent two submissions. All screenshots use sample data.

**Row #3 shows how to spot a submission still in progress.** The first journal rejected the paper in April, so both cards for that submission have a pale, almost white tint. The May submission to another journal keeps its original blue.

[Get started](#start-on-windows) · [Overview by journal](#overview-by-journal) · [Search](#find-a-submission) · [Save, undo and redo](#saving-undo-and-redo) · [Record a submission](#record-a-submission) · [Multiple submissions](#multiple-submissions) · [Add a status](#add-a-status) · [Manage statuses](#manage-statuses) · [Enter hex colors](#enter-hex-colors) · [Keyboard shortcuts](#navigate-the-timeline) · [JSON format](#json-format)

## Start on Windows

1. Install Python 3.11 or later with Tcl/Tk. The standard library covers everything except Excel export.
2. Extract the ZIP into a writable folder. If you already have a submission log, place it beside [submission-logger.pyw](submission-logger.pyw).
3. Double-click the script. The app opens the **most recently modified** JSON file in that folder. Check the path in the title bar. You can drop a different JSON file onto the window or right-click and choose **Open log**.
4. If there is no log, start typing in the empty editor. Press **Ctrl + S** to create a timestamped `submissions-….json` file beside the script. Closing an untouched window or discarding the first edits creates no log.

The interface defaults to English. To switch to Chinese, press **Ctrl + ,**, select **简体中文** under **Language**, and click **Save** in Settings.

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

## Saving, undo and redo

**Manual saving is the default.** Edit several records, then press **Ctrl + S** once to write all changes. Switching cards, searching, changing views and exporting to Excel leave the JSON file untouched in this mode.

**The background shows the event. The outline shows the save state of the selected submission.** Here the same rejection card keeps its pink background while the author edits the title.

| Red outline · Edits pending | Green outline · No pending edits |
| --- | --- |
| ![Red outline around the February rejection during an edit](Picture/14-unsaved-en.png) | ![Green outline around the same rejection after saving](Picture/15-saved-en.png) |

For example, edit the title on #1 and the journal on #2. Both show a red outline when you revisit them. An untouched record still shows green. After **Ctrl + S**, both edited records show green too.

When you close the window, refresh or open another log with unsaved changes, the app asks whether to save.

![Save changes prompt with Yes, No and Cancel. The button language follows Windows.](Picture/29-confirm-en.png)

| Choice | Result |
| --- | --- |
| Yes | Save all changes and continue. If the save fails, the window stays open with your input intact. |
| No | Discard the unsaved edits and keep the previous file contents. |
| Cancel | Return to the current window with all edits intact. |

**To enable autosave**, press **Ctrl + ,**, open **Table and startup**, check **Autosave** and click **Save**. The app writes any valid pending changes, then saves after about one second without typing and before switching records or closing. Clear the checkbox to switch back to manual saving.

- **Ctrl + Z** in the editor or timeline cancels pending input first. With no pending input, it reverses the latest change in the open log, including a deletion or decision.
- **Ctrl + Shift + Z** redoes the last change you undid. Press it again to move forward another step. For example, if you accidentally undo a review update, redo brings back its name and date.

In manual mode, undo and redo change the working copy. Press **Ctrl + S** to keep the result. Saved history survives a restart. Discarding edits leaves that history intact. Saving a new edit clears remaining redo steps for that log. Neither shortcut changes records while you type a search query.

- **Settings → Undo steps** controls how many saved changes to keep per log. The default is **50**. Choose 0–1000 and click **Save**. Lowering the limit trims older steps across logs. Zero disables saved undo and redo history.
- **Clear all undo history** clears both undo and redo for every log under this Windows user after confirmation. It takes effect immediately, even if you then cancel Settings. Submission files and custom status preferences stay intact.

If the outline stays red after **Ctrl + S**, check the message for invalid dates, URLs, duplicate field names or file permissions. The app keeps your input so you can fix the problem and try again.

<details>
<summary>View undo limits and language settings</summary>

![Settings with the undo limit set to 50 and a button to clear all history](Picture/02-settings.png)

</details>

## Record a submission

Press **Ctrl + N** or use **Ctrl + wheel** to scroll down to the **+** row and click a blank cell. The editor suggests the next numeric ID. The status and date stay empty until you enter a journal, title or URL. Then the app adds **Submitted** with today's date. You can also choose **Submitted** first. For an older submission, replace the suggested date with the actual date.

![New submission with ID 5 and the journal field focused](Picture/03-new-en.png)

An optional URL must begin with `https://` or `http://`. The pointer changes to a hand over the blue link. Click to edit the address or **Ctrl + click** to open it in your default browser.

### Send the same paper to another journal

Scroll right and click the **blank cell at the far end of the paper's row**. The editor keeps the manuscript ID and gives you empty fields for the new journal, title and link. Enter the actual submission date. The card will appear in that period, even if you clicked a different column.

![Selecting the last blank cell on row 4 starts another submission with ID 4](Picture/18-parallel-en.png)

You can use this for a resubmission or for parallel submissions where permitted. Each journal has an independent history. To update an existing submission, select one of its cards.

### Multiple submissions

**Allow multiple submissions** is on by default. Press **Ctrl + ,** and open **Table and startup** to change it.

![Manuscript 4 was submitted twice to one journal in April, then sent to a second journal in May. The editor shows both April submission dates.](Picture/27-repeat-en.png)

| To record | What to do |
| --- | --- |
| A second submission to the same journal | Select the existing record and choose **Submitted** in a new status row. Both dates appear in the same history. |
| A submission to another journal | Click a blank cell on the same manuscript row. Keep the ID and enter the new journal. Each record has its own status history and decision. |

Turning this option off prevents new duplicate **Submitted** entries and new overlapping submissions for the same ID. You can submit again on or after the previous decision date. Existing histories are still readable and editable. If the app blocks a pending edit, you can re-enable the option and click **Save** to retry without losing your input. In manual mode, press **Ctrl + S** afterward to write the log.

## Add a status

1. Select a card and check the journal and submission date in the editor.
2. Open the blank **Status** dropdown below the URL, or type a new name such as `With Editor`. The date defaults to today. Press **Enter** to select it and type `2026-04-14` to replace it.
3. Press **Enter** again for the next blank row. Select **Under Review** and enter its date, or leave the row blank.

![The editor shows Submitted, With Editor and Under Review in matching colors with a blank row for the next status](Picture/17-progress-en.png)

The seven built-in statuses appear in the language you choose in Settings. Their initial order is shown below.

| English | 简体中文 |
| --- | --- |
| Submitted | 已提交 |
| Under Review | 外审中 |
| Revision | 返修中 |
| Major Revision | 大修 |
| Minor Revision | 小修 |
| Accepted | 已录用 |
| Rejected | 已拒稿 |

![The seven default statuses, followed by the saved custom name With Editor](Picture/09-date-en.png)

New custom names appear at the end of the list. You can [move frequently used options up](#manage-statuses). An existing `Under Review` entry uses the built-in choice and appears only once in the list. You can search in either language and record multiple rounds of review or revision on different dates. Each dropdown label uses the same text color as the corresponding status and date in the editor.

Click a card to highlight its row, then edit the name or date. Clearing the name clears that date. A half-filled row or a date before submission keeps the outline red. Press **Ctrl + S** to see the error. Drag the divider upward to see more rows.

## Record a decision

Select a card for the correct journal. In the next blank **Status** row choose **Rejected** or **Accepted** and check the date. After saving, the card backgrounds for that submission fade toward white while the text keeps its color. Removing the decision restores the original backgrounds. Each record needs at least one **Submitted** entry and can have at most one decision.

Click **Remove** next to a decision or custom status to clear that event. You can also click its card and press **Delete** or **Backspace**. If a record has several **Submitted** cards, deleting one removes that date only. Deleting the last **Submitted** card removes the whole record and its statuses. Other records on the same row stay intact. In a text box, these keys edit text.

## Manage statuses

Press **Ctrl + ,** and open **Manage statuses**. The list includes both built-in and custom options.

| Status | Reorder | Change text and card colors | Rename or remove |
| --- | --- | --- | --- |
| Submitted, Accepted, Rejected | Yes | Fixed | No |
| Under Review, Revision, Major Revision, Minor Revision | Yes | Yes | No |
| Custom names | Yes | Yes | Yes |

### Arrange the dropdown and change colors

1. Select a row and click **Move up** or **Move down**. You can also use **Alt + ↑** or **Alt + ↓**. In the example, **With Editor** moves just below **Submitted**.
2. Select **Under Review** and choose **Text color** and **Card color**. The two previews show the active and decided versions.
3. Click **Save** and reopen the dropdown. The new order and colors survive restarts and language changes. The timeline and JSON history still follow the event dates.

![Manage statuses with With Editor in second place and a new text color and background for Under Review](Picture/25-order-en.png)

| Initial dropdown | After saving |
| --- | --- |
| ![Under Review is second and With Editor is last](Picture/09-date-en.png) | ![With Editor is second and Under Review is now berry red](Picture/26-dropdown-en.png) |

You can rename a custom choice or merge it into another custom or built-in status. Changes to records apply to **the open log only**.

### Correct the same typo across submissions

1. Select the misspelled **With Editro** in the list. Type or select **With Editor** under **New name**.
2. If that name exists, the button changes to **Merge**. Check the number of matching entries and the preview of the target colors.
3. Click **Merge**, then **Save**. Both entries in this example now use the existing With Editor spelling, text color and background. In manual mode, press **Ctrl + S** in the main window to update the file.

![Merging two entries named With Editro into With Editor, with the destination colors previewed](Picture/22-status-manager-en.png)

Matching ignores letter case. The merge keeps distinct dates and combines duplicate entries for the same submission on the same date. If the result would create two decisions or add a repeated submission while multiple submissions are disabled, the app reports the conflict and leaves the log unchanged.

### Rename a status and keep its colors

Select a custom status, then type an unused name. Double-click the row or press **F2** to start with the old spelling. Click **Rename** and **Save**. The example changes `Editor Assigned` to `Handling Editor Assigned` and retains its green palette.

![Renaming a custom status to a new name keeps its original colors](Picture/24-rename-en.png)

You can stage several changes in Settings. Click **Save** to apply them to the window. In manual mode press **Ctrl + S** to write the log. With history enabled, **Ctrl + Z** reverses the entire batch of record changes. **Ctrl + Shift + Z** reapplies it. To correct just one card, edit the status row in the main window.

### Remove a choice or change its colors

**Remove choice** takes a name off the dropdown while keeping existing records and dates intact. Click **Save** to apply. To bring it back, check **Show removed choices**, select the name and click **Restore choice → Save**.

### Enter hex colors

1. In **Manage statuses**, click the **Text color** cell for **Under Review** and enter `#3354aa`. Enter `#eaf0ff` in its **Card color** cell.
2. Compare the **In progress** and **Decided** previews. Each updates as soon as you enter six hex digits. The `#` is optional and either letter case works.
3. Click **Save** to keep the colors. An incomplete or invalid code gets a red border and must be corrected before saving. You can also use the color pickers below the table.

![Direct hex entry for the text and card background of Under Review, with a live preview](Picture/28-hex-en.png)

The three fixed colors for Submitted, Accepted and Rejected are read-only. The four review and revision statuses and all custom statuses support direct editing.

![Revision Requested with custom purple lettering and a pale background in both preview states](Picture/23-status-colors-en.png)

**Save** applies the colors to matching statuses across local logs and future Excel exports. **Reset colors** restores the original built-in colors or the first colors assigned to a custom name. **Cancel** discards unsaved changes to the list and colors.

## Add fields

Use the **Field** and **Value** row below the status rows for details such as a tracking number or editor's name. These details stay in the editor. A blank row appears as you type. Press **Enter** to move to the value, then **Enter** again to move to the next name.

Use unique names. A name such as *Editor* is available on other submissions without copying the value. Click **Remove** to drop the field from the current submission. Drag the horizontal divider upward to see more rows.

![Editor with Manuscript No. and Editor fields and a blank row underneath](Picture/04-fields-en.png)

## Overview by journal

Click **Timeline** between the date and **Daily**, **Monthly** or **Yearly**. The date stays on the left, the middle label changes to **Overview**, and the time scale disappears. Click **Overview** to return to your previous time scale.

![The timeline controls read 2026-01, Timeline and Daily from left to right](Picture/31-timeline-en.png)

Each row is a manuscript and each column is a journal. Follow manuscript **#1** across the example below. Its first journal rejected it in February. The **Urban Ecology** cell shows the entire second submission, from March 12 through acceptance on May 18.

![Overview with four manuscript rows and three journals. The April 21 Under Review entry is selected inside the Urban Ecology cell.](Picture/30-overview-en.png)

- **Select a step.** Click its date, status or the space beside it. The outline surrounds the whole cell. A short bar marks the selected line, and the editor shows the corresponding submission and status.
- **Find a step.** Press **Ctrl + F** and type a journal, manuscript title, status or full date. For a long history, the matching line scrolls into view.
- **Start a submission.** Click an empty cell to prefill the manuscript ID and journal. Click the **+ New journal** column to enter another journal, or the bottom **+** row for a new manuscript. Selecting an empty cell alone creates no record. Submissions without a journal appear under **No journal**.
- **Keep separate histories.** If you submit the same paper to the same journal several times, the histories occupy separate sections of one cell. Selecting a line edits only its submission. The row shows the latest available submission title. The editor shows the title as it was submitted to the selected journal.

Journal names are sorted alphabetically. Capitalization and surrounding spaces do not create separate columns. Switching layouts keeps your selection and editor contents. In manual mode, press **Ctrl + S** to save.

## Navigate the timeline

By default, opening a log shows the **bottom right** of the recorded data. The highest manuscript ID is at the bottom and the latest period is on the right. Scroll to reveal the blank column and **+** row. Press **Ctrl + ,** and use **Table and startup** to change the following options.

| Setting | Default | Other choices |
| --- | --- | --- |
| Open at | Bottom right | Top left, top right or bottom left |
| Mouse wheel | Horizontal, Ctrl for vertical | Vertical, Ctrl for horizontal |
| Cards in a cell | Side by side | Stacked |
| Allow multiple submissions | On | Off to restrict duplicate submissions and overlapping review periods |
| Autosave | Off | On to save after a short typing pause |

The window and view preference remembers the window geometry, layout and time scale. **Open at** controls the starting corner in either layout. The editor always scrolls vertically. **Cards in a cell** applies to the timeline only.

| Side by side | Stacked |
| --- | --- |
| ![Two April events side by side on row 4](Picture/19-horizontal-en.png) | ![The same April events stacked on row 4](Picture/20-vertical-en.png) |

Click the text to the right of **Timeline** to cycle through **Monthly**, **Daily**, and **Yearly**. Click the year to toggle the year-month display. Right-click the date header to show empty columns, then enable **Compact empty columns** to narrow gaps.

The last column always shows the period after the latest event, including custom statuses. If the latest event is May 20, 2026, the blank column shows May 21 in Daily, June in Monthly and 2027 in Yearly. Hiding or compacting gaps leaves that column available. A new log starts with the current period and the next one.

![Daily view with quiet days compressed between submissions](Picture/06-daily-en.png)

| Shortcut | Action |
| --- | --- |
| Ctrl + F | Open search or select the current query |
| Enter / Shift + Enter in search | Go to the next / previous match |
| Esc | Close search and keep the selected card |
| Ctrl + Z | Cancel pending input or undo the previous change |
| Ctrl + Shift + Z | Redo the last change you undid |
| Ctrl + N | Start a submission |
| Ctrl + S | Save all changes to the current log |
| Ctrl + , | Open settings |
| Alt + ↑ / Alt + ↓ in Manage statuses | Move the selected dropdown option up or down |
| Ctrl + click on URL | Open the link |
| Enter in a status or field | Move from name to date or value, then to the next row |
| Wheel / Ctrl + wheel | Scroll horizontally / vertically by default |
| Shift + wheel | Scroll horizontally in either mode |
| Shift + drag a row or column divider | Resize all rows or columns |
| F5 | Reload the log and reset row heights and column widths |

## Export to Excel

Install the optional dependency in the same Python environment as the viewer.

```powershell
python -m pip install openpyxl
```

Choose a layout, right-click, and select **Export to Excel**. In manual mode the workbook includes valid unsaved changes and leaves the JSON file untouched.

- **Timeline** follows the card layout and colors, including the trailing date column. Titles appear in comments and submission links are clickable.
- **Overview** creates `Submissions_Overview.xlsx` with one row per manuscript and one column per journal. Each cell lists full dates and statuses on separate lines. Blank lines separate submissions. A cell with one submission links to its URL. When several submissions share a cell, the comment lists their titles and URLs. The insertion row and column are omitted.

Review links and comments before sharing. Custom fields stay in the JSON log.

## JSON format

Each object represents one submission record. Keep the same `id` for the same manuscript. The `status` array contains at least one `submitted` entry and at most one decision, either `accepted` or `rejected`. With multiple submissions enabled, you can store several `submitted` dates in one record. The intermediate entries can include `Under Review`, `Revision`, `Major Revision`, `Minor Revision` and your own names. Each entry has a `name` and a `date` in `YYYY-MM-DD` format. All other fields hold text.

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
- Preferences, including autosave, the dropdown order, built-in color choices and multiple submission setting, live in `%APPDATA%\SubmissionViewer\settings.json`. The undo and redo history in `%APPDATA%\SubmissionViewer\undo.sqlite3` can contain earlier record details. It follows the local file path and is independent of the window memory setting.
- The same local database remembers custom colors and removed dropdown choices across logs and restarts. Clearing history keeps those choices. Moving just the JSON file to another computer preserves the names and dates. New colors are assigned on that computer.
- Moving a log starts a separate history. If another app changes the file, the viewer blocks conflicting writes. Copy your pending text elsewhere before pressing **F5**. In manual mode, choose **No** to discard the working copy and reload the latest file. Check the new contents before reapplying your edits.
