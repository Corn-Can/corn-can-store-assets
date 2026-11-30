"""Render selected sheet ranges to PNG (real LibreOffice output) for covers."""
import sys, subprocess, os
from openpyxl import load_workbook
src, outdir, prefix = sys.argv[1], sys.argv[2], sys.argv[3]
areas = dict(a.split("=") for a in sys.argv[4:])
wb = load_workbook(src)
for ws in wb.worksheets:
    if ws.title in areas:
        ws.print_area = areas[ws.title]
        ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.sheet_state = "visible"
    else:
        ws.sheet_state = "hidden"
tmp = os.path.join(outdir, prefix + ".xlsx")
wb.save(tmp)
subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", outdir, tmp], check=True, capture_output=True)
subprocess.run(["pdftoppm", "-r", "200", "-png", os.path.join(outdir, prefix + ".pdf"), os.path.join(outdir, prefix)], check=True)
