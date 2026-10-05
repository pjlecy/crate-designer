# Drawing templates

Copy your company SolidWorks drawing template into this folder.

- `.drwdot` is a drawing document template. This is the usual file to use.
- `.slddrt` is a sheet format (title block). The macro creates a drawing from SolidWorks' own default drawing template (the path stored in your SolidWorks settings, not a path in this project) and then applies this sheet format.

The folder travels with the project. A file name here works on the work PC and on another PC. An absolute path stored from one machine is used only when that file is still there; otherwise the macro looks for the same file name in this folder.

## What the macro reads

1. **Drawing template** on Designer Calculator (cell AF84, the named range `DrawingTemplate`). Save the workbook after you change it. The macro reads the saved file.
2. This file, `drawing_template.txt`, when the cell is blank or `(use folder)`. One path. Comment lines (`#` or `'`) are ignored.
3. The only `.drwdot` or `.slddrt` in this folder, when neither of those is set.

`(browse)` in the cell opens a file dialog on the next export (or a numbered list if the dialog cannot open). The chosen path is written back into `drawing_template.txt`. Set the cell back to `(use folder)` and save so the next export reuses it.

More than one template and no chosen path skips the drawing. The part is still saved. The finish message and `Exports\crate_designer_log.txt` name the files it found.

`Create drawing` (cell AF85, `DrawingExport`) is `Yes` unless you set it to `No`.
