
import pandas as pd
import subprocess
import shutil
import os
from pathlib import Path

# ==========================================
# 1. PROJECT PATHS
# ==========================================

BASE_DIR = Path(__file__).parent

EXCEL_FILE = BASE_DIR / "Codes.xlsx"
PDF_FOLDER = BASE_DIR / "PDFs"
REPORT_FOLDER = BASE_DIR / "Reports"

REPORT_FOLDER.mkdir(exist_ok=True)

# ==========================================
# 2. FIND SUMATRA PDF
# ==========================================

candidates = [
    shutil.which("SumatraPDF.exe"),
    Path(os.environ.get("LOCALAPPDATA", ""))
    / "SumatraPDF" / "SumatraPDF.exe",
    Path(os.environ.get("PROGRAMFILES", ""))
    / "SumatraPDF" / "SumatraPDF.exe",
    Path(os.environ.get("PROGRAMFILES(X86)", ""))
    / "SumatraPDF" / "SumatraPDF.exe"
]

SUMATRA = next(
    (p for p in candidates if p and p.is_file()),
    None
)

if SUMATRA is None:
    raise FileNotFoundError("SumatraPDF.exe nahi mila!")

# ==========================================
# 3. VALIDATE FILES
# ==========================================

if not EXCEL_FILE.exists():
    raise FileNotFoundError("Codes.xlsx nahi mili!")

if not PDF_FOLDER.exists():
    raise FileNotFoundError("PDFs folder nahi mila!")

# ==========================================
# 4. READ EXCEL CODES
# ==========================================

df = pd.read_excel(
    EXCEL_FILE,
    dtype={"Code No.": str}
)

if "Code No." not in df.columns:
    raise ValueError("Code No. column missing hai!")

codes = (
    df["Code No."]
    .dropna()
    .astype(str)
    .str.strip()
)

codes = list(dict.fromkeys(c for c in codes if c))

# ==========================================
# 5. FIND PDF FILES
# ==========================================

pdf_files = {
    file.stem.strip().casefold(): file
    for file in PDF_FOLDER.glob("*.pdf")
}

# ==========================================
# 6. MATCH CODES
# ==========================================

matched_pdfs = []
missing_codes = []

for code in codes:

    pdf = pdf_files.get(code.casefold())

    if pdf:
        matched_pdfs.append(pdf)
    else:
        missing_codes.append(code)

# ==========================================
# 7. DISPLAY RESULTS
# ==========================================

print("\n========== MATCHING RESULTS ==========")

for pdf in matched_pdfs:
    print("MATCHED:", pdf.name)

print("\nTotal Codes:", len(codes))
print("Matched PDFs:", len(matched_pdfs))
print("Missing Codes:", len(missing_codes))

# ==========================================
# 8. SAVE MISSING REPORT
# ==========================================

pd.DataFrame({
    "Missing Code": missing_codes
}).to_excel(
    REPORT_FOLDER / "Missing_Codes.xlsx",
    index=False
)

# ==========================================
# 9. PRINT CONFIRMATION
# ==========================================

print_results = []

if not matched_pdfs:

    print("\nNo matching PDF found.")

else:

    print("\n========== PRINT QUEUE ==========")

    for number, pdf in enumerate(matched_pdfs, 1):
        print(f"{number}. {pdf.name}")

    print("\nPrint Mode: BLACK & WHITE")
    print("Total PDFs:", len(matched_pdfs))

    confirmation = input(
        "\nPrint all PDFs in BLACK & WHITE? (YES/NO): "
    )

    # ======================================
    # 10. BLACK & WHITE PRINTING
    # ======================================

    if confirmation.strip().upper() == "YES":

        for pdf in matched_pdfs:

            try:

                result = subprocess.run(
                    [
                        str(SUMATRA),
                        "-print-to-default",
                        "-print-settings",
                        "monochrome",
                        "-silent",
                        str(pdf.resolve())
                    ],
                    capture_output=True,
                    text=True,
                    timeout=120
                )

                if result.returncode == 0:

                    status = "Print command accepted"

                    print(
                        "PRINT REQUEST ACCEPTED:",
                        pdf.name
                    )

                else:

                    status = (
                        f"Failed: Return code {result.returncode}"
                    )

                    print("PRINT FAILED:", pdf.name)

                print_results.append({
                    "PDF Name": pdf.name,
                    "Print Mode": "Black & White",
                    "Status": status,
                    "Return Code": result.returncode
                })

            except subprocess.TimeoutExpired:

                print("TIMEOUT:", pdf.name)

                print_results.append({
                    "PDF Name": pdf.name,
                    "Print Mode": "Black & White",
                    "Status": "Timeout",
                    "Return Code": "Timeout"
                })

            except Exception as error:

                print("ERROR:", pdf.name, error)

                print_results.append({
                    "PDF Name": pdf.name,
                    "Print Mode": "Black & White",
                    "Status": str(error),
                    "Return Code": "Error"
                })

    else:

        print("\nPrinting cancelled.")

        for pdf in matched_pdfs:

            print_results.append({
                "PDF Name": pdf.name,
                "Print Mode": "Black & White",
                "Status": "Cancelled",
                "Return Code": "-"
            })

# ==========================================
# 11. SAVE PRINT REPORT
# ==========================================

pd.DataFrame(
    print_results,
    columns=[
        "PDF Name",
        "Print Mode",
        "Status",
        "Return Code"
    ]
).to_excel(
    REPORT_FOLDER / "Print_Report.xlsx",
    index=False
)

# ==========================================
# 12. FINAL SUMMARY
# ==========================================

accepted = sum(
    item["Status"] == "Print command accepted"
    for item in print_results
)

failed = len(print_results) - accepted

print("\n========== FINAL SUMMARY ==========")

print("Total Excel Codes:", len(codes))
print("Matched PDFs:", len(matched_pdfs))
print("Missing Codes:", len(missing_codes))
print("Accepted Requests:", accepted)
print("Failed / Cancelled:", failed)

print("\nReports saved successfully.")
print("PRINT MODE: BLACK & WHITE")
print("\nPROCESS FINISHED!")
