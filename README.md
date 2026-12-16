# Certificate Name Placer

Make personalized certificates in minutes: upload a **blank certificate** and an **Excel list of names**, place the name once, and the app creates one certificate per person, as PDF and/or PNG files.

---

## 1. Start the app

### Option A: the ready-made program (easiest)
Download **[`dist/Certificate Name Placer.exe`](dist/Certificate%20Name%20Placer.exe)** (on GitHub: open the file, then click **Download raw file**) and double-click it.
Nothing else needs to be installed. If Windows shows "Windows protected your PC", click **More info → Run anyway**.

### Option B: run from the source files
1. Install **Python 3.10 or newer** from <https://www.python.org/downloads/>.
   During installation, tick **"Add python.exe to PATH"**.
2. Double-click **`setup.bat`** (one time only; needs internet).
3. Double-click **`run.bat`** to start the app (every time).

> If you prefer the command line:
> ```
> pip install -r requirements.txt
> python main.py
> ```

---

## 2. Make your certificates

The window has three parts: the **steps** on the left, the **certificate preview** in the middle and the **Design** panel on the right.

| Step | What to do |
|---|---|
| **1. Certificate** | Click **Upload certificate** and choose your certificate *without* a name on it (PNG, JPG or PDF). For a PDF with several pages, choose the page to use. |
| **2. Names** | Click **Upload Excel file** (.xlsx, .xls, or .csv). The app finds the name column by itself; check it next to **Column**. If first and last names are in separate columns, open **More options** and tick **Join with other columns**. |
| **Place the name** | **Click on the certificate** where the name should go. **Drag** the name to move it; the **arrow keys** move it 1 pixel (**Shift** + arrow = 10). |
| **Design** | On the right: **Font, Style, Size, Color, Align**. Keep **Fit long names** on and click **Check the longest name** to make sure every name fits. |
| **Preview** | Use **‹ ›** above the certificate (or Page Up / Page Down) to flip through the names. |
| **3. Save** | Check the folder and tick **PDF files** and/or **PNG images**. |
| **Generate** | Click **Generate … certificates**, then **Open folder** in the summary window. |

Extra settings (letter spacing, capital letters, exact X / Y position, outline, shadow, a combined PDF, a ZIP file…) are folded away under **More options**, so the screen stays simple.

### Example
Excel:

| No. | Full Name |
|---|---|
| 1 | Juan Dela Cruz |
| 2 | Maria Santos |
| 3 | Pedro Reyes |

Result:
```
Certificates/
├── Juan_Dela_Cruz.pdf
├── Maria_Santos.pdf
└── Pedro_Reyes.pdf
```

---

## 3. Features

**Excel**
- Detects the columns and the header row automatically, even when there is a title row above the table.
- Names are used exactly as typed (spelling and capitalization are kept). Only extra spaces are removed.
- Empty rows are skipped, and the app tells you how many.
- Several sheets: choose the sheet. Separate First / Middle / Last name columns can be joined.

**Name placement**
- Exact X / Y position in pixels of the template (**More options → Position**); a cross-hair shows the point while you move the name.
- **Alignment** (Left / Center / Right) decides whether X is the start, middle or end of the name, so centered names stay centered whatever their length.
- **Vertical alignment** (Top / Middle / Baseline / Bottom) decides which part of the text sits on Y. Use **Baseline** to make the letters sit exactly on a printed line.
- **Fit long names**: set a maximum width (green dashed box). Names that are too wide are made smaller automatically; the box turns red if a name still does not fit.
- Buttons to center the name on the page.

**Text**
- Any font installed on the computer, plus your own **.ttf / .otf** files (click the font, then **Add font file…**).
- Style (Regular, Bold, Italic…; a simulated bold is offered when a font has no bold), size, color (ready-made swatches, or **+** for any color), letter spacing.
- Capitalization: as typed / UPPERCASE / Title Case.
- Optional outline and soft shadow.

**Output**
- One **PDF** and/or **PNG** per person, an optional **combined PDF** with everyone, and an optional **ZIP** file.
- File names come from the names: `Juan Dela Cruz` → `Juan_Dela_Cruz.pdf`. Optional numbering: `001_Juan_Dela_Cruz.pdf`.
- **Duplicate names** get a number: `Juan_Dela_Cruz.pdf`, `Juan_Dela_Cruz_2.pdf`.
- **Never overwrites without asking**: if files already exist, choose *Replace*, *Keep both*, or *Cancel*.
- Progress bar, a **Cancel** button, and a summary of successful and failed certificates.
- Your design and choices are remembered for the next time.

**Quality**
- The template is never changed, cropped or stretched.
- PNG output keeps the template's full resolution.
- PDF output keeps the original template inside the PDF (a PDF template stays sharp vector artwork) and adds the name at print quality (600 DPI for PDF templates).
- The preview uses exactly the same drawing code as the export, so what you see is what you get.

---

## 4. Tips

- Use a **high-resolution template** (for A4: about 3508 × 2480 px, or a PDF) for sharp prints.
- Click **Check the longest name** before generating.
- Type any name into **More options → Preview** to test special cases (e.g. *María Cristina de los Santos-Villanueva Jr.*).
- Turn off **Show guides on the certificate** (More options) to see the certificate exactly as it will print.
- Zoom with **Ctrl + mouse wheel** or the **− / +** buttons above the preview; click the **%** to see 100 %, and **Fit** to see the whole page.

Keyboard shortcuts: **Ctrl+O** template · **Ctrl+L** Excel list · **Ctrl+G** generate · **Ctrl + / Ctrl −** zoom · **Ctrl+0** fit · **Page Up / Page Down** previous / next name.

---

## 5. Create the Windows program (.exe)

Double-click **`build_exe.bat`**. After a minute or two you get:

```
dist\Certificate Name Placer.exe
```

Copy that single file to any Windows 10/11 PC and double-click it. Python is not needed there.

The batch file runs this PyInstaller command (you can also run it yourself):

```
pip install pyinstaller
pyinstaller --noconfirm --clean --onefile --windowed ^
    --name "Certificate Name Placer" ^
    --icon "assets\app_icon.ico" ^
    --add-data "assets;assets" ^
    --collect-data customtkinter ^
    main.py
```

> Windows SmartScreen may warn about a new, unsigned program the first time. Click **More info → Run anyway**.

---

## 6. Troubleshooting

| Problem | Solution |
|---|---|
| "Python is not installed" | Install Python (see Option B) and tick *Add python.exe to PATH*. |
| Excel file cannot be read | Close it in Excel. If it is very old or unusual, open it in Excel and *Save As → Excel Workbook (.xlsx)*. |
| A file "is open in another program" during generation | Close the PDF/PNG viewer showing that certificate and generate again. |
| A font looks different / is missing | Use **Add font file** to load the exact .ttf / .otf file. |
| Something unexpected happens | Details are saved in `%APPDATA%\CertificateNamePlacer\error.log`. |
| Check that a new PC can create certificates | Run `"Certificate Name Placer.exe" --selftest C:\Temp\test` (or `python main.py --selftest C:\Temp\test`). It creates sample certificates there and writes `selftest.txt` saying PASSED or FAILED. |

Settings are stored in `%APPDATA%\CertificateNamePlacer\` (delete that folder to reset everything).

---

## 7. For developers

```
CertificateNamePlacer/
├── main.py                   # entry point, error reporting
├── gui.py                    # main window, preview canvas, all user actions
├── widgets.py                # theme, icons, reusable widgets and dialogs
├── certificate_processor.py  # templates, text rendering, PDF/PNG export, batch generation
├── excel_handler.py          # reading .xlsx/.xls/.csv, header & name-column detection
├── font_manager.py           # finding installed fonts, custom font files
├── assets/                   # app icon
├── requirements.txt
├── setup.bat / run.bat / build_exe.bat
```

- **Coordinates**: all positions and sizes are pixels of the template's working image (the image itself, or the PDF page rendered at 300 DPI).
- **Rendering**: `render_name()` draws the name on a transparent layer using font metrics (not the letters' shapes) for vertical alignment, so every name sits on the same baseline. Letter spacing keeps the font's kerning.
- **PDF output** uses PyMuPDF: the original page (or the embedded original image) plus the name layer. The combined PDF shares one copy of the template across all pages, so it stays small. ReportLab is not needed for this.
- **Excel** is read with openpyxl (.xlsx) and xlrd (.xls). pandas is not needed, which keeps the program small and fast to start.
- **PyMuPDF is pinned to 1.x**: version 2.x adds about 200 MB of AI/layout dependencies the app does not use.
