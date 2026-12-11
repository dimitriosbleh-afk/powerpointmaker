"""Check this computer has everything the planner kit needs.

Run from anywhere:  python SETUP\\check_setup.py
Prints OK / MISSING for each item and what to do about anything missing.
"""
import glob
import importlib
import os
import shutil
import subprocess
import sys

KIT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
problems = []


def report(ok, what, fix=""):
    print(("  OK       " if ok else "  MISSING  ") + what)
    if not ok:
        problems.append((what, fix))


print("Planner kit setup check:", KIT)
print()
print("Python")
v = sys.version_info
report((v.major, v.minor) == (3, 12), "Python 3.12 (this is %d.%d.%d)" % (v.major, v.minor, v.micro),
       "Install SETUP\\installers\\python-3.12.10-amd64.exe (tick 'Add python.exe to PATH').")
for mod, pkg in [("pptx", "python-pptx"), ("lxml", "lxml"), ("fitz", "PyMuPDF"),
                 ("PIL", "pillow"), ("docx", "python-docx"), ("markitdown", "markitdown")]:
    try:
        importlib.import_module(mod)
        report(True, "python package " + pkg)
    except Exception:
        report(False, "python package " + pkg, "Double-click SETUP\\INSTALL.bat.")

print()
print("Node.js")
node = shutil.which("node")
ver = subprocess.run([node, "--version"], capture_output=True, text=True).stdout.strip() if node else ""
report(bool(node), "node on PATH (%s)" % (ver or "not found"),
       "Install SETUP\\installers\\node-v24.15.0-x64.msi.")
if node:
    r = subprocess.run([node, "-e", "for (const p of ['pdfkit','sharp','react-icons/pi','@resvg/resvg-js','jszip','image-size']) require(p)"],
                       cwd=KIT, capture_output=True, text=True)
    report(r.returncode == 0, "node packages in node_modules load",
           "From the kit folder run: npm install   (needs internet). " + r.stderr.strip()[:200])

print()
print("Fonts")
WIN = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
USER = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts")
need = ["arial.ttf", "arialbd.ttf", "calibri.ttf", "calibrib.ttf"]
if os.path.isdir(os.path.join(KIT, "og_planner")):
    need += ["VICPCD_.TTF", "VICPCS_.TTF"]
for f in need:
    ok = any(os.path.exists(os.path.join(d, f)) for d in (WIN, USER))
    report(ok, "font " + f, "Victorian school fonts (VIC*.TTF) must be installed into C:\\Windows\\Fonts.")
if os.path.isdir(os.path.join(KIT, "og_planner")):
    cloud = glob.glob(os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "FontCache", "4",
                                   "CloudFonts", "Dreaming Outloud Pro", "*.ttf"))
    report(bool(cloud), "Dreaming Outloud Pro (Microsoft 365 cloud font, enabler sheet headings)",
           "Open Word, pick the font 'Dreaming Outloud Pro' and type a word once so Office downloads it. "
           "Without it the enabler headings fall back to Calibri.")

print()
print("LibreOffice (renders slides to images for visual QA)")
soffice = [p for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                       r"C:\Program Files (x86)\LibreOffice\program\soffice.exe") if os.path.exists(p)]
report(bool(soffice), "LibreOffice soffice.exe",
       "Install LibreOffice from https://www.libreoffice.org/download/ (default location).")

print()
print("Kit files")
tmpl = glob.glob(os.path.join(KIT, "templates", "*.pptx")) + glob.glob(
    os.path.join(KIT, "og_planner", "OG_LITERACY_PLANNER_TEMPLATE.pptx"))
report(bool(tmpl), "template deck", "The kit folder is incomplete - copy it again from the USB.")

print()
if problems:
    print("%d thing(s) to fix:" % len(problems))
    for what, fix in problems:
        print(" -", what + ":", fix)
    sys.exit(1)
print("Everything is ready.")
