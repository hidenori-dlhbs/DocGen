# Document Generator  (Excel data + Word template → .docx / .pdf)

## Setup
1. Install Python 3.9+ (on Linux also: `sudo apt install python3-tk`)
2. `pip install -r requirements.txt`
3. For **PDF output** install LibreOffice (free, https://www.libreoffice.org)
   – or have Microsoft Word + `pip install docx2pdf`.

## Run
    python app.py
Try it with `python make_samples.py` first (creates sample_data.xlsx + sample_template.docx).

## How to use
1. Upload the Excel file (first row = column names; pick the sheet if there are several).
2. Upload the Word template (.docx).
3. Choose output type (Word / PDF) and generate type (single / separate).
4. The popup opens with the template. Either
   * drag-select any text (e.g. `{{Name}}` or `____`) → choose the Excel column → **Map**, or
   * press **Auto-detect** – `{{Name}}`, `<<Name>>`, `[[Name]]`, `{Name}` are matched to
     columns with the same name automatically.
5. (Separate files) choose which column names each file. Press **Generate**.

## Notes
* Every occurrence of a mapped text is replaced, in body, tables, headers and footers.
  Fonts, bold, tables and images of the template are preserved.
* Combined .docx: Word keeps one header/footer, so header data comes from record 1
  (the app warns you). Combined PDF and separate files don't have this limit.
* Text inside text-boxes/shapes is not replaced.

## Theme
Use the **Theme** box (top-right of the main window) to switch between System, Light and Dark.
It changes instantly, including the popups. The app starts in System mode; to change the starting
theme edit `DEFAULT_THEME` near the top of `app.py`. (The choice is not saved – the app stores no data.)

## Copyright & disclaimer
© 2026 Pragshu Deb. Free for everyone to use.
This software runs entirely on your own computer and does not store, collect or send any data.
Please check generated documents before official use; the software is provided "as is", without warranty.

Pull request test
