# Submission Logger

**English** · [简体中文](README.zh-CN.md) · [Download the latest release](https://github.com/Enoogo/submission-logger/releases/latest)

Track each manuscript from its first submission to the final decision. One row contains all the journals a paper has been submitted to. Click a card to edit its details. Changes save to a local JSON file, and **Ctrl + Z** still works after you reopen the app.

![Monthly timeline showing four manuscripts, six submissions and an accepted paper selected](Picture/01-overview.png)

Follow **#1** across the first row. The paper was submitted on January 6, rejected on February 9, sent to another journal on March 12, and accepted on May 18. All screenshots use sample data.

## Start on Windows

1. Install Python 3.11 or later with Tcl/Tk. The standard library covers everything except Excel export.
2. Extract the release into a writable folder. If you already have a submission log, place it beside [submission-logger.pyw](submission-logger.pyw).
3. Double-click the script. The app opens the **most recently modified** JSON file in that folder. Check the path in the title bar. You can drop a different JSON file onto the window or right-click and choose **Open log**.
4. If the folder contains no logs, start typing in the empty editor. The first valid edit creates a timestamped `submissions-….json` file beside the script. Opening and closing an untouched window creates no log.

To switch the interface to Chinese, press **Ctrl + ,**, select **简体中文** under **Language**, and click **Save** in Settings.

If double-clicking does nothing, run these commands in PowerShell from the script folder. Close the Tk test window before running the second command.

```powershell
python -m tkinter
python .\submission-logger.pyw
```

## Autosave and undo

After about **one second** without typing, the app writes your edits together. You can immediately click another card, open another log, or close the window. The app saves pending changes first. **Saved** in the upper right confirms the write.

- **Undo** or **Ctrl + Z** first cancels pending input. With no pending edits, it reverses the latest saved change in the open log, including a deletion or decision. Each undo updates the file immediately.
- **Settings → Undo steps** controls how many saved changes to keep per log. The default is **50**. Choose 0–1000 and click **Save**. Lowering the limit trims older steps across logs. Zero disables saved history.
- **Clear all undo history** removes every log's undo steps for this Windows user after confirmation. It takes effect immediately, even if you then cancel Settings. The submission files stay unchanged.

If you see **Not saved**, check the dates, URL, and custom field names. Invalid input stays in the editor. The app blocks switching records and closing until you correct the problem or undo the pending edits.

![Settings with the undo limit set to 50 and a button to clear all history](Picture/02-settings.png)

## Record a submission

Press **Ctrl + N** or click a blank cell in the **+** row. The editor suggests the next numeric ID and today's date, even if you clicked a past month. For an older submission, change **Submitted** to the actual date, such as `2026-03-12`.

![New submission with ID 5 and the journal field focused](Picture/03-new.png)

Enter the journal and title. An optional URL must begin with `https://` or `http://`. Hold **Ctrl** and click the URL field to open it in your default browser.

**Sending the same paper to another journal?** Click an empty cell on the original manuscript's row. Keep its ID and enter the new details. If all cells are occupied, press **Ctrl + N** and replace the suggested ID with the original one. Editing an existing card changes that submission's history.

## Record a decision

Select the blue submission card. Check the box beside the red **Rejection date** or green **Acceptance date**, then confirm the date. You can also type directly into either date field. Each submission can have one decision, dated on or after submission.

![Acceptance date dialog with an editable date](Picture/09-date.png)

Click a card and press **Delete** or **Backspace** to remove it. Deleting a red or green card clears only the decision. Deleting a blue card removes the submission and its outcome. In a text box, these keys edit text.

## Add fields

Type a name in the last blank row below the URL. Another row appears as you type. Press **Enter** to move to the value, then **Enter** again to move to the next name. You can also click directly into another field or card.

Use unique names. A name such as *Editor* is available on other submissions without copying the value. Click **Remove** to drop the field from the current submission. Drag the horizontal divider upward to see more rows.

![Editor with Manuscript No. and Editor fields and a blank row underneath](Picture/04-fields.png)

## Navigate the timeline

Click the view name in the upper left to cycle through **Monthly**, **Daily**, and **Yearly**. Click the year to toggle the year-month display. Right-click the date header to show empty columns, then enable **Compact empty columns** to narrow gaps.

![Daily view with quiet days compressed between submissions](Picture/06-daily.png)

| Shortcut | Action |
| --- | --- |
| Ctrl + Z | Undo pending input or the last saved change |
| Ctrl + N | Start a submission |
| Ctrl + S | Write pending changes immediately |
| Ctrl + , | Open settings |
| Ctrl + click on URL | Open the link |
| Enter in a custom field | Move from name to value to the next name |
| Ctrl or Shift + mouse wheel | Scroll horizontally |
| Shift + drag a row or column divider | Resize all rows or columns |
| F5 | Reload the log and reset row heights and column widths |

## Export to Excel

Install the optional dependency in the same Python environment as the viewer.

```powershell
python -m pip install openpyxl
```

Choose a timeline view, right-click, and select **Export to Excel**. The workbook includes titles in comments and submission links. Review both before sharing. Custom fields stay in the JSON log.

## Files, backups and conflicts

- Keep your JSON log for migration and make periodic copies in a separate folder. This version uses undo history in place of rewriting a full `.json.bak` on every save. Existing backups are left alone.
- Preferences and undo history live in `%APPDATA%\SubmissionViewer\settings.json` and `%APPDATA%\SubmissionViewer\undo.sqlite3`. History can contain earlier record details. It follows the local file path and is independent of the window memory setting.
- Renaming or moving a log starts a separate history. If another app changes the file, the viewer blocks conflicting writes. Copy your pending text elsewhere, press **Ctrl + Z** to cancel those edits, then **F5** to reload. Old steps that no longer match the file are discarded.
