# Print Assist

Print Assist is a Windows-first Python desktop app that combines mixed printable files into one clean, print-ready PDF.

## Supported file types (current)

- PDF
- JPG / JPEG
- PNG
- BMP
- TIF / TIFF
- DOC / DOCX (Microsoft Word required on Windows)
- XLS / XLSX / XLSM / XLSB (Microsoft Excel required on Windows)
- MSG (Microsoft Outlook required on Windows)

## What it does

- Add multiple files using file picker.
- Add a folder and import supported files from that folder (non-recursive).
- Add Client Folder to import supported direct files plus supported files from direct child Attachments/Attachment/Email Attachments folders (non-recursive beyond those folders).
- Shows selected files in a tree with vertical and horizontal scrollbars for long file lists/paths.
- Groups each Outlook email's extracted attachments beneath that email; email groups can be collapsed or expanded.
- Sorts the upload list by manual order, filename A–Z, or Outlook email date/time while preserving attachment groups.
- Main controls are grouped into Import, File list/order, and Output/action rows for a clearer layout.
- Bottom controls stay visible when resizing the main window, PDF preview, and splitter; lists and page previews use the remaining space.
- Reorder file order (Move Up / Move Down).
- Remove selected files or clear all.
- Choose output location/name.
- Create an in-app preview of one combined PDF with A4-fitted pages.
- Save the final combined PDF from the in-window preview.
- Open preview or saved PDF externally.
- Open output folder.
- Split a PDF into smaller files by marking breaks on a page preview or typing page ranges.
- Rename and extract ZIP files, giving the files inside short names.

## Install

1. Install Python 3.12 for Windows from https://www.python.org/downloads/windows/ (the default per-user install is fine).
2. Double-click **Install Print Assist Dependencies.bat**. It installs the packages in `requirements.txt` for your
   Windows user. Packages you already have at a suitable version are left alone.
3. Double-click **Create Print Assist Shortcut.bat**. It puts a **Print Assist** icon on your desktop. If Print Assist is
   already pinned to the taskbar, that icon is updated too.

The icon runs `main.py` in this folder, with no console window. So updating the folder from GitHub updates the program:
close Print Assist and open it again. If you move the folder, run **Create Print Assist Shortcut.bat** again.

Until December 2026 the icon opened a separately built `PrintAssist.exe`, which had to be rebuilt after every update.
That build is no longer used. Any `build`, `dist` and `.venv` folders left in this folder by it can be deleted once the
icon has been replaced.

## Run from a command line

```bash
pip install -r requirements.txt
python main.py
```

## Preview and output behavior

- "Preview Print Assist PDF" generates a temporary combined preview PDF using the same build pipeline as final output.
- Preview generation runs in a background worker so the main window stays responsive during longer conversions.
- Preview progress now updates per file with status text showing which file is being processed.
- Preview is shown in-app with page navigation and zoom, and displays both the overall PDF page number and the current source file's page number and page count.
- Image pages can be cropped interactively in the preview by dragging around the area to keep.
- Outlook email pages can be trimmed at a selected horizontal line; later pages belonging to that same `.msg` are removed while separately listed attachments remain.
- Preview edits are non-destructive and include Undo Edit and Reset Edits controls.
- The current preview page can be deleted without changing or deleting its source file, document, email, or attachment.
- Preview includes an in-window File Summary view listing source file order, type, page range, page count, and full source path.
- "Save Final PDF" copies the exact preview PDF to the selected output path so reviewed pages match saved output.
- Preview should match final output as closely as possible because both use the same combined-PDF generation process.
- Output defaults to: `Print Assist - YYYYMMDD_HHMMSS.pdf`
- If all selected files come from one folder, that folder is used as default save location.
- PDF pages are fitted onto A4 (portrait/landscape chosen automatically), centered, no cropping.
- Images are placed one per portrait A4 page; landscape images are rotated to fit, centered, no cropping.
- Word/Excel/MSG files are converted to temporary PDFs first, then added to the combined output PDF.
- `.msg` conversion uses an unattended Outlook-to-Word export styled to closely match Outlook's Memo Style, so large email batches can be previewed without a Microsoft Print to PDF save dialog for every message.
- Landscape pages produced while converting `.msg` emails are rotated onto portrait pages so email output remains portrait.
- Adding or dropping a `.msg` automatically places the email first, followed by its visible printable attachments in Outlook order.
- Nested attached `.msg` emails are expanded up to five levels. Hidden inline/signature images and unsupported attachments are skipped.
- Excel output may span multiple pages based on workbook print areas and page setup.
- Folder import reads direct child files only (subfolders are ignored in this version), which is useful for quickly loading files from an Outlook macro's saved Attachments folder.
- Add Client Folder is designed for Outlook macro client folders where a saved `.msg` is in the parent folder and saved attachments are in an `Attachments` (or `Attachment` / `Email Attachments`) subfolder.
- On Windows, whole Outlook email messages and individual Outlook attachments can be dragged directly into the file list; Print Assist saves the dropped virtual item to a temporary file for the current session.

## Current limitations

- Drag-and-drop supports Windows Explorer files/folders and Outlook attachments on Windows, with `tkinterdnd2` used as a fallback when native Windows drag/drop is unavailable.
- If drag/drop is unavailable in the local environment, Add Files, Add Folder, and Add Client Folder remain fully supported.
- Word/Excel/MSG conversion requires installed Microsoft Office/Outlook on Windows.
- External PDF printing depends on Windows/default PDF print handling behavior.
- Printer selection, duplex, tray selection, paper selection, and other advanced print options are not implemented yet.

## Rename and extract ZIP files

1. Select one or more ZIP files in the file list and click **Rename + Extract ZIP**. With nothing selected, it uses every
   ZIP in the list, or asks you to choose if there are none.
2. Choose where the extracted folder should go.

Each ZIP gets its own new `ZIP name - renamed` folder. The files inside get short names such as `A1.docx` and `A2.pdf`,
and stay in the same subfolders. `Name_Mapping.csv` lists each file's original name. The ZIP and the contents of the files
are not changed.

Windows Explorer and many other programs cannot open a file whose full path, including all its folders, is longer than
259 characters. If a path would be too long, Print Assist shortens the ZIP name part of the new folder's name. If that is
not enough, it extracts nothing from that ZIP and asks you to choose a folder with a shorter path.

## Split PDFs for a converter

1. Select a PDF in the file list and click **Split PDF**, or click **Split PDF** and choose a file.
2. Browse the original pages with **Previous**, **Next**, or a page number. Use **Zoom In** to read statement headings and dates.
3. On the first page of the next statement, click **Split before this page**. Repeat for each file you want to create. Use **Remove split here** to join that file back to the preceding one.
4. Alternatively, type the exact **Page ranges**, such as `1-5, 6-10, 11-20`, and click **Apply Ranges**. Marking splits and typing ranges update the same output list.
5. Review the filenames, ranges, and page counts. Choose a filename prefix and destination folder, then click **Export Split PDFs**.
6. Click **Open Export Folder** to find the separate PDFs ready for your converter.

You choose every split point. The app starts with the whole PDF and does not
detect statement dates or suggest breaks. All pages must be included exactly
once, in their original order, so missing or overlapping ranges are caught
before export. Page numbers refer to positions in the source PDF, not printed
bank sheet numbers.

Splitting copies the original PDF pages, preserving selectable text, page sizes,
cropping, rotation, and annotations. It does not use the combined PDF's A4 print
layout. Scanned PDFs can also be split manually without OCR. The source remains
unchanged and each export creates a new `Filename prefix - split` folder; repeat
exports get a numbered folder. Export runs in the background and failed exports
remove their partial output. Password-protected PDFs need an unlocked copy first.

## Planned future enhancements

- Direct print button
- Save/load file batches
