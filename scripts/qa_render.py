#!/usr/bin/env python3
"""Render a PPTX (or PDF) to slidetemp/*.png via LibreOffice + PyMuPDF.

A thinner, more forgiving twin of pptx_to_images.py: it passes absolute Windows
paths to soffice and reports soffice's own stderr when the conversion fails.

    python scripts/qa_render.py output/deck.pptx [--dpi 110] [--prefix slide]
    python scripts/qa_render.py --clean
"""

import argparse
import os
import shutil
import subprocess
import sys
import tempfile

SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"
SLIDETEMP = "slidetemp"


def find_soffice():
    if os.path.isfile(SOFFICE):
        return SOFFICE
    found = shutil.which("soffice")
    if found:
        return found
    raise SystemExit("soffice not found")


def to_pdf(src, workdir):
    exe = find_soffice()
    cmd = [exe, "--headless", "--norestore", "--invisible",
           "--convert-to", "pdf", "--outdir", workdir, src]
    result = subprocess.run(cmd, capture_output=True, text=True, timeout=900)
    pdf = os.path.join(workdir, os.path.splitext(os.path.basename(src))[0] + ".pdf")
    if not os.path.exists(pdf):
        raise SystemExit("conversion failed\nstdout: %s\nstderr: %s"
                         % (result.stdout, result.stderr))
    return pdf


def render(pdf, out_dir, prefix, dpi, first, last):
    import fitz

    os.makedirs(out_dir, exist_ok=True)
    doc = fitz.open(pdf)
    zoom = dpi / 72.0
    matrix = fitz.Matrix(zoom, zoom)
    made = []
    stop = min(last or doc.page_count, doc.page_count)
    for index in range(first - 1, stop):
        page = doc.load_page(index)
        pix = page.get_pixmap(matrix=matrix)
        path = os.path.join(out_dir, "%s-%03d.png" % (prefix, index + 1))
        pix.save(path)
        made.append(path)
    doc.close()
    return made


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("source", nargs="?")
    parser.add_argument("--dpi", type=int, default=110)
    parser.add_argument("--prefix", default="slide")
    parser.add_argument("--out", default=SLIDETEMP)
    parser.add_argument("--first", type=int, default=1)
    parser.add_argument("--last", type=int, default=0)
    parser.add_argument("--clean", action="store_true")
    args = parser.parse_args()

    if args.clean:
        shutil.rmtree(args.out, ignore_errors=True)
        print("removed %s/" % args.out)
        return

    if not args.source:
        parser.error("source required")

    src = os.path.abspath(args.source)
    if src.lower().endswith(".pdf"):
        pdf = src
        made = render(pdf, args.out, args.prefix, args.dpi, args.first, args.last)
    else:
        workdir = tempfile.mkdtemp(prefix="qa_render_")
        try:
            pdf = to_pdf(src, workdir)
            made = render(pdf, args.out, args.prefix, args.dpi, args.first, args.last)
        finally:
            shutil.rmtree(workdir, ignore_errors=True)

    print("wrote %d image(s) to %s/" % (len(made), args.out))


if __name__ == "__main__":
    main()
