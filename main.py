"""
Certificate Name Placer
=======================
Start the application:  python main.py   (or double-click run.bat)

Creates personalized certificates from a blank certificate template
(PNG / JPG / PDF) and a list of names in an Excel file.
"""

import datetime
import os
import sys
import traceback


def _log_dir() -> str:
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    path = os.path.join(base, "CertificateNamePlacer")
    os.makedirs(path, exist_ok=True)
    return path


def _write_log(text: str) -> str:
    path = os.path.join(_log_dir(), "error.log")
    try:
        with open(path, "a", encoding="utf-8") as fh:
            fh.write(f"\n===== {datetime.datetime.now():%Y-%m-%d %H:%M:%S} =====\n{text}\n")
    except OSError:
        pass
    return path


def _show_error(title: str, message: str) -> None:
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(title, message, parent=root)
        root.destroy()
    except Exception:
        print(f"{title}: {message}", file=sys.stderr)


def self_test(out_dir: str) -> int:
    """Check that every component works in this installation, without the window.

    Usage:  python main.py --selftest <folder>      (or the .exe with the same arguments)
    Creates sample templates, an Excel list and certificates in <folder> and
    writes the result to <folder>/selftest.txt.
    """
    lines, ok = [], True
    try:
        os.makedirs(out_dir, exist_ok=True)
        import openpyxl
        from PIL import Image, ImageDraw

        import certificate_processor as cp
        import excel_handler as eh
        from font_manager import default_font_face

        img = Image.new("RGB", (1754, 1240), "#FFFDF7")
        ImageDraw.Draw(img).rectangle([20, 20, 1733, 1219], outline="#1E3A8A", width=12)
        png_path = os.path.join(out_dir, "selftest_template.png")
        img.save(png_path)
        doc = cp.fitz.open()
        page = doc.new_page(width=842, height=595)
        page.draw_rect(page.rect + (20, 20, -20, -20), color=(0.1, 0.2, 0.5), width=4)
        pdf_path = os.path.join(out_dir, "selftest_template.pdf")
        doc.save(pdf_path)
        doc.close()

        wb = openpyxl.Workbook()
        wb.active.append(["No.", "Full Name"])
        for i, n in enumerate(["Juan Dela Cruz", "Maria Santos", "Pedro Reyes", "Juan Dela Cruz"], 1):
            wb.active.append([i, n])
        xlsx = os.path.join(out_dir, "selftest_names.xlsx")
        wb.save(xlsx)
        sheet = eh.load_workbook(xlsx).best_sheet()
        cols = sheet.columns(True)
        names = sheet.extract_names(sheet.guess_name_columns(cols, True), True).names
        lines.append(f"Excel: {len(names)} names read: {names}")
        ok &= len(names) == 4

        face = default_font_face()
        lines.append(f"Font: {face.family} {face.style} ({face.path or 'built-in'})")
        for label, path in (("PNG template", png_path), ("PDF template", pdf_path)):
            tpl = cp.load_template(path)
            style = cp.TextStyle(font_family=face.family, font_style=face.style, font_path=face.path,
                                 font_size=round(tpl.height * 0.07), x=tpl.width / 2, y=tpl.height / 2,
                                 max_width=tpl.width * 0.6)
            opts = cp.ExportOptions(output_dir=os.path.join(out_dir, label.split()[0].lower()),
                                    save_pdf=True, save_png=True, combined_pdf=True, make_zip=True)
            res = cp.BatchGenerator(tpl, style, cp.plan_outputs(names, opts), opts).run()
            good = len(res.succeeded) == len(names) and not res.failed and res.combined_path and res.zip_path
            ok &= bool(good)
            lines.append(f"{label}: {len(res.succeeded)} created, {len(res.failed)} failed, "
                         f"files={len(res.files)}, combined={bool(res.combined_path)}, zip={bool(res.zip_path)}"
                         + ("" if not res.failed else f" {res.failed}"))
    except Exception:
        ok = False
        lines.append(traceback.format_exc())
    report = ("SELF-TEST PASSED" if ok else "SELF-TEST FAILED") + "\n" + "\n".join(lines) + "\n"
    try:
        with open(os.path.join(out_dir, "selftest.txt"), "w", encoding="utf-8") as fh:
            fh.write(report)
    except OSError:
        pass
    if sys.stdout:
        print(report)
    return 0 if ok else 1


def main() -> int:
    if len(sys.argv) >= 3 and sys.argv[1] == "--selftest":
        return self_test(sys.argv[2])

    if sys.platform == "win32":
        try:  # own taskbar icon instead of the Python one
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("CertificateNamePlacer.App")
        except Exception:
            pass

    try:
        from gui import APP_NAME, App
    except ImportError as exc:
        _show_error("Certificate Name Placer",
                    "A required component is missing:\n\n"
                    f"{exc}\n\nPlease run setup.bat (or: pip install -r requirements.txt) and try again.")
        return 1

    app = App()

    def report(exc_type, exc_value, exc_tb):
        details = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        log = _write_log(details)
        from tkinter import messagebox
        messagebox.showerror(APP_NAME, f"Something went wrong:\n\n{exc_value}\n\n"
                                       f"Your work is still open. Details were saved to:\n{log}", parent=app)

    app.report_callback_exception = report
    app.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
