# Windows test checklist: v1.4.0

v1.4.0 has passed the automated tests, but those tests use a stand-in for
Microsoft Publisher. This checklist covers what only a real Windows PC with
Publisher can confirm. The most important sections come first.

Record each result as **pass**, **fail** or **not tested**. For a failure,
write down what happened and keep the log file (see "Before you start").

## Before you start

- [ ] Windows version: ______ Publisher version: ______
- [ ] Download `pub_to_pdf_convert.exe` from the
      [v1.4.0 release](https://github.com/lukecarnold-jpg/pub_to_pdf_convert/releases/tag/v1.4.0).
- [ ] Make a test folder with **copies** of 5–10 `.pub` files: small and large,
      one with images, one in a subfolder, and two with the same name in
      different subfolders. Never test on the only copy of an archive.
- [ ] Know where the app keeps its data: `%LOCALAPPDATA%\pub_to_pdf_convert`.
      It holds `log.txt`, `settings.json` and `converted.sqlite3`.
- [ ] Optional, for a clean start: rename that folder before testing, and put
      it back afterwards to keep your settings.

## 1. Basic conversion with Publisher

- [ ] The EXE opens with no error, and the window title shows v1.4.0.
- [ ] Set **Converter** to **Microsoft Publisher**, so the tests use
      Publisher and not LibreOffice.
- [ ] Add one small file with **Add .pub files** and click **Convert to PDF**.
      Status becomes **Done** and the **PDF** column shows the path.
- [ ] Double-click the row: the PDF opens and matches the `.pub` file.
- [ ] Afterwards, Task Manager shows no `MSPUB.EXE` left running.
- [ ] Add the test folder with **Add folder** and **Include subfolders** on.
      Every file is listed, including the subfolder ones, and all convert.
- [ ] The two same-named files produce two separate PDFs; neither overwrites
      the other.

## 2. Your own Publisher window is left alone

The app now closes only the Publisher processes it started. This has not
been checked with real Publisher.

- [ ] Open Publisher yourself with a new, **unsaved** publication.
- [ ] Convert 2–3 files with the app.
- [ ] Your Publisher window is still open and your unsaved publication is
      still there.
- [ ] Repeat with **Reuse Publisher between files** on.
- [ ] Repeat with a forced timeout (section 4). Your Publisher window
      should survive that too.

## 3. Reuse mode

Microsoft's documentation suggests that reusing one Publisher for several
files may not work. Treat this mode as unconfirmed until this section passes.

- [ ] Turn on **Reuse Publisher between files (faster)** and convert the whole
      test folder.
- [ ] Every file is **Done**, and each PDF shows the right document (not a
      copy of the previous file).
- [ ] No Publisher error dialogs appear. Turn on **Show Publisher window while
      converting** for a second run to watch for them.
- [ ] Only one `MSPUB.EXE` runs during the batch, and none is left afterwards.
- [ ] Optional: with more than 25 files, the batch still completes (Publisher
      is restarted every 25 files).
- [ ] Note roughly how long the batch takes with reuse on and off.

If reuse mode fails, note the error from the log; the app should restart
Publisher and carry on with the next file.

## 4. Timeouts and Stop

- [ ] Set **Per-file timeout (s)** to `1` and convert a large file. Its status
      becomes **Timed out**, no `MSPUB.EXE` is left running, and the next file
      still converts.
- [ ] Set the timeout back to `300`.
- [ ] Start a batch and click **⏸ Pause**, then **Resume**. The batch continues.
- [ ] Start a batch and click **⏹ Stop**. It stops promptly, the current file
      shows **Cancelled**, no partial `~….partial.pdf` file is left behind, and
      no `MSPUB.EXE` is left running.
- [ ] Start a batch and close the window. The app asks before stopping.
- [ ] **↻ Retry failed** converts only the failed and timed-out files.

## 5. Skip existing and changed files (new in v1.4.0)

Use an output folder for this section so the PDFs are easy to check.

- [ ] Turn on **Skip files with an up-to-date PDF** and convert the test folder.
- [ ] Click **Clear list**, add the folder again and convert. Every file shows
      **Skipped**, and no new PDFs appear.
- [ ] Open one `.pub` in Publisher, make a visible change, save it, and convert
      again. Only that file converts. Its PDF is **replaced** (same name) and
      shows the change.
- [ ] Open a different file's PDF in a PDF editor, change and save it. Then
      change and save that file's `.pub` and convert again. The edited PDF is
      **kept**, and the new one gets a numbered name such as `name (2).pdf`.
- [ ] Copy a `.pub` to a new place with Explorer and convert the copy. Note
      whether it converts (expected) and what name its PDF gets.
- [ ] With the skip option off and **Overwrite existing PDFs** off, converting
      again makes numbered PDFs; with overwrite on, it replaces them.

## 6. The window (by eye)

The layout was measured in tests but has never been looked at on Windows.

- [ ] At its opening size, the file list, options, **▶ Convert to PDF**, the
      progress bar and the **Log** are all visible, with no clipped text.
- [ ] Repeat on a small or low-resolution screen (768 pixels high if
      possible) and at 125% or 150% display scaling.
- [ ] Resizing the window: only the file list and the log change height.
- [ ] **🌓 Theme** switches themes and everything stays readable.
- [ ] Drag a `.pub` file and a folder onto the file list; both are added.
- [ ] Hover over a few options; tooltips appear.
- [ ] Clicking **Convert to PDF** when every file is **Done** asks whether to
      convert them all again.
- [ ] **🗎 Save report** writes a CSV that opens in Excel with the right
      statuses and paths.
- [ ] Settings (output folder, options, last folder) are remembered after
      closing and reopening the app.

## 7. Output options

- [ ] **Save PDFs in this folder** with **Keep subfolder structure** on
      recreates the subfolders; with it off, every PDF goes in one folder.
- [ ] **Quality intent**: Printing and Minimum both work; Minimum gives a
      smaller file.
- [ ] **Print style**: try one other style, such as a booklet. The PDF uses it.
- [ ] **PDF/A compatible** produces a PDF that a PDF/A checker (for example
      Acrobat's Preflight) accepts.
- [ ] **Include document properties** off: compare the PDF's properties
      (title, author) with a PDF made with it on.
- [ ] **Open folder when finished** opens Explorer at the output folder.

## 8. Command line

Run these in Command Prompt from the folder with the EXE. `start /wait` makes
Command Prompt wait, so `%ERRORLEVEL%` is the app's exit code.

- [ ] `start /wait pub_to_pdf_convert.exe convert C:\Test -r -o C:\Test\PDF --report C:\Test\report.csv`
      then `echo %ERRORLEVEL%`: files convert, the report is written, and the
      code is `0`.
- [ ] Run it again with `--skip-existing`: every file is skipped, code `0`.
- [ ] Add a damaged or renamed non-Publisher file as `bad.pub`: code `1`, and
      the report lists it as failed.
- [ ] A folder with no `.pub` files: code `2`.
- [ ] `--reuse-publisher` converts the folder like the GUI's reuse mode.
- [ ] Press Ctrl+C during a run: it stops, with code `130` and no
      `MSPUB.EXE` left running.

## 9. LibreOffice (optional)

Only if LibreOffice is installed.

- [ ] Set **Converter** to LibreOffice and convert the test folder. Files
      convert; note any layout differences from the Publisher PDFs.
- [ ] Converting while LibreOffice is open yourself works and leaves your
      LibreOffice window alone.

## Reporting back

For each failure, note the section and step, what you expected, what
happened, and attach `%LOCALAPPDATA%\pub_to_pdf_convert\log.txt` (and the
saved CSV report, if there is one).
