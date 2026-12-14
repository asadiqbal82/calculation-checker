# Calculation Checker

Upload your file. Get a deep check of every calculation.

**Live app:** https://calculation-checker-by-asad.streamlit.app/

## What it does
Checks the calculations in quotations, invoices and BOQs (Excel, Word or PDF) and shows where each mistake is.

- Qty x Rate = Amount on every line
- Subtotal, discount, VAT and grand total
- Correct value and difference for every mistake
- Small rounding differences shown separately, not counted as mistakes
- Excel and PDF report for one file or all files

## How to use
1. Upload a file in each row (or tick "Use the sample files instead").
2. Press **Check** on a row, or **Check all files**.
3. See the result and download the report.

## Run on your computer
pip install -r requirements.txt
py make_samples.py
py -m streamlit run app.py

## Built with
Python, Streamlit, pandas, openpyxl, python-docx, pdfplumber, reportlab

## Note
The sample files are made up. Please do not upload real company documents to the public app.

## License
Apache License 2.0
