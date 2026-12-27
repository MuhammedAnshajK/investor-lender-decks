#!/bin/sh
# Rebuild the models, decks and PDFs. Needs Python 3 with openpyxl, Node.js with
# pptxgenjs (npm install), and LibreOffice for the PDFs and recalculated workbooks.
set -e
python3 build_models.py                      # models/*.xlsx and data/*.json
node build_decks.js                          # decks/*.pptx
soffice --headless --convert-to pdf --outdir decks decks/*.pptx
mkdir -p /tmp/recalc && soffice --headless --convert-to xlsx --outdir /tmp/recalc models/*.xlsx
python3 verify.py /tmp/recalc                # Excel formulas match the Python engine
cp /tmp/recalc/*.xlsx models/                # ship workbooks with calculated values
python3 make_images.py                       # README contact sheets
