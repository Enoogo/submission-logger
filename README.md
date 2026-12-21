# Submission Logger

**English** · [简体中文](README.zh-CN.md)

Track journal submissions, rejections, and acceptances on a single timeline. Each row follows one manuscript across journals. Click a card to edit the record in the panel below the timeline. Your data stays in a local JSON file.

![Monthly timeline with the accepted submission selected](Picture/01-overview.png)

Follow manuscript **#1** from left to right. It was submitted on January 6, rejected on February 9, submitted to another journal on March 12, and accepted on May 18. The screenshot uses sample data.

## Get started on Windows

Use Python 3.11 or later with Tcl/Tk. The viewer uses the standard library for everyday editing. Only Excel export requires an extra package.

1. Download [submission_viewer.pyw](submission_viewer.pyw) into a dedicated folder.
2. Place an existing log beside the script. To start fresh, create a UTF-8 file named `submission_log.json` containing just `[]`. Check that Windows hasn't added a hidden `.txt` extension.
3. Double-click the script. **Check the path in the title bar** before editing. The viewer opens the most recently modified JSON file in the script folder. Keep unrelated JSON files and archived copies in a subfolder.
4. To switch logs, drop a JSON file onto the window or right-click and choose **Open log**. Switching files does not merge them.

If double-clicking does nothing, run these commands in PowerShell from the script folder. Close the Tk test window before running the second command.

```powershell
python -m tkinter
python .\submission_viewer.pyw
```

## Record a submission

Press **Ctrl + N** or click an empty cell in the **+** row. The viewer assigns the next numeric ID and fills in today's date, even when you click a past month. For older submissions, change **Submitted** to the actual date, such as `2026-03-12`.

![New submission with an automatically assigned ID](Picture/03-new.png)

Enter the journal, title, and optional link, then press **Ctrl + S**. Links must start with `https://` or `http://`. Use consistent journal names so the journal count stays accurate.

**Submitting the same paper to another journal?** Click an empty cell on the original manuscript's row. Keep its ID and enter the new details. If the row is full, press **Ctrl + N** and replace the suggested ID with the original one. Editing an existing card changes that submission's history.

## Record a decision

Select the blue submission card. Check the rejection or acceptance box and confirm the date, or enter the decision date in the editor and press **Ctrl + S**. Red cards indicate rejection and green cards indicate acceptance.

Each submission can have one outcome, dated on or after submission. If a paper was rejected and later accepted elsewhere, record each decision on its own submission. Decision cards do not increase the submission count.

## Edit details and add fields

Click a card to edit it. Use **+ Field** to add details such as a manuscript number or editor. Choose a unique name that doesn't overlap with a built-in field. Save before switching records. **Revert** discards unsaved edits.

![Editor with Manuscript No. and Editor fields](Picture/04-fields.png)

## Navigate the timeline

Click the view name in the upper left to switch between **Daily**, **Monthly**, and **Yearly**. Click the date beside it to toggle between year and year-month labels.

Right-click the date header to show empty columns, then enable **Compact empty columns** to narrow gaps. Drag column or row dividers to adjust spacing.

![Daily view with quiet days compressed between submissions](Picture/06-daily.png)

| Shortcut | Action |
| --- | --- |
| Ctrl + N | Start a submission |
| Ctrl + S | Save the current record |
| Ctrl + , | Open settings |
| Ctrl or Shift + mouse wheel | Scroll horizontally |
| F5 | Reload the log and reset row heights and column widths |

English is the default interface language. Press **Ctrl + ,**, select **简体中文** under **Language**, and click **Save** to switch to Chinese. Settings also control menu visibility, item order, and whether the viewer remembers the window and view.

![Settings window with language and menu options](Picture/02-settings.png)

## Export to Excel

Install the optional dependency in the same Python environment as the viewer.

```powershell
python -m pip install openpyxl
```

Choose the desired timeline view, right-click, and select **Export to Excel**. Save the workbook as an `.xlsx` file. Review comments and submission links before sharing. The workbook omits custom fields, so keep the JSON log for backups and migration.

## Back up and recover your log

Each successful rewrite replaces the adjacent `.json.bak` file with the previous contents of the log. **Only one previous version is retained.**

If you accidentally delete a record, stop saving and close the viewer. Copy both files to a separate folder. Rename a copy of the backup to `recovered.json` and open it in the viewer to verify the records.

If the viewer reports an external change, copy any unsaved edits elsewhere, check which window has the latest data, then press **F5** and reapply your edits.

To move to another computer, copy the script and JSON log together. Windows preferences are stored separately in `%APPDATA%\SubmissionViewer\settings.json`.
