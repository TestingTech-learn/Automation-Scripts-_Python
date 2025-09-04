import os
import re
import pandas as pd
import pdfplumber

# -----------------------------
# Config
# -----------------------------
csv_file = "regular_classification_grouped.csv"
pdf_file = "BPTYear4RegularPSR (1) 1.pdf"


# -----------------------------
# Helpers
# -----------------------------
def normalize_column(df, col):
    df[col] = (
        df[col]
        .astype(str)
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
        .replace(["", "nan", "NaN"], pd.NA)
    )
    return df


# -----------------------------
# College-wise Report (Regular only)
# -----------------------------
def generate_college_wise_report(csv_file, pdf_file):
    if not os.path.exists(csv_file):
        print(f"⚠️ Skipping College-wise: {csv_file} not found")
        return
    if not os.path.exists(pdf_file):
        print(f"⚠️ Skipping College-wise: {pdf_file} not found")
        return

    categories = ["Distinction", "First Class", "Pass"]

    # Load CSV
    csv_data = pd.read_csv(csv_file)
    csv_data.columns = csv_data.columns.str.strip()
    for col in categories:
        if col in csv_data.columns:
            csv_data = normalize_column(csv_data, col)

    # Parse PDF
    pdf_records = {c: [] for c in categories}
    pdf_totals = {c: 0 for c in categories}

    with pdfplumber.open(pdf_file) as pdf:
        current_category = None
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue
            for line in text.split("\n"):
                line = line.strip()

                if "Distinction" in line:
                    current_category = "Distinction"
                    continue
                elif "First Class" in line:
                    current_category = "First Class"
                    continue
                elif re.match(r"^Pass(?!ed)", line, re.IGNORECASE):
                    current_category = "Pass"
                    continue

                if line.startswith("Total") and current_category:
                    m = re.search(r"(\d+)", line)
                    if m:
                        pdf_totals[current_category] = int(m.group(1))
                    continue

                regnos = re.findall(r"\d{10}", line)
                for reg in regnos:
                    if current_category:
                        pdf_records[current_category].append(reg)

    # Compare
    csv_sets = {
        col: set(csv_data[col].dropna().unique())
        for col in categories if col in csv_data.columns
    }
    pdf_sets = {col: set(pdf_records[col]) for col in categories}
    csv_totals = {
        col: csv_data[col].dropna().nunique()
        for col in categories if col in csv_data.columns
    }

    results = []
    for cat in categories:
        if cat not in csv_sets:
            continue
        common = csv_sets[cat] & pdf_sets[cat]
        only_csv = csv_sets[cat] - pdf_sets[cat]
        only_pdf = pdf_sets[cat] - csv_sets[cat]
        csv_total, pdf_total = csv_totals.get(cat, 0), pdf_totals.get(cat, 0)

        for reg in common:
            results.append({"Category": cat, "RegNo": reg, "Status": "Match"})
        for reg in only_csv:
            results.append({"Category": cat, "RegNo": reg, "Status": "Only in CSV"})
        for reg in only_pdf:
            results.append({"Category": cat, "RegNo": reg, "Status": "Only in PDF"})
        results.append({
            "Category": cat,
            "RegNo": f"Total ({cat})",
            "CSV_Total": csv_total,
            "PDF_Total": pdf_total,
            "Status": "Match" if csv_total == pdf_total else "Total Mismatch"
        })

    return pd.DataFrame(results)


# -----------------------------
# Subject-wise Report (Supplementary only)
# -----------------------------
def generate_subject_wise_report(csv_file, pdf_file, debug=False):
    if not os.path.exists(csv_file):
        print(f"⚠️ Skipping Subject-wise: {csv_file} not found")
        return
    if not os.path.exists(pdf_file):
        print(f"⚠️ Skipping Subject-wise: {pdf_file} not found")
        return

    csv_data = pd.read_csv(csv_file)
    csv_data.columns = csv_data.columns.str.strip()
    for col in csv_data.columns:
        csv_data = normalize_column(csv_data, col)

    pdf_records, pdf_totals = {}, {}
    current_subject = None

    with pdfplumber.open(pdf_file) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            text = page.extract_text()
            if not text:
                continue
            lines = [ln.strip() for ln in text.split("\n")]

            i = 0
            while i < len(lines):
                line = lines[i]

                if debug:
                    print(f"[Pg {page_num}] {repr(line)}")

                # --- detect subject header starting with "PASSED IN" ---
                if line.upper().startswith("PASSED IN"):
                    subj = line[len("PASSED IN"):].strip()

                    # check continuation line
                    if i + 1 < len(lines):
                        nxt = lines[i+1].strip()
                        if (not re.search(r"\d", nxt)) and (not nxt.upper().startswith("TOTAL")) and (not nxt.upper().startswith("PASSED IN")):
                            subj += " " + nxt.strip()
                            i += 1   # skip continuation

                    current_subject = subj
                    pdf_records.setdefault(current_subject, [])
                    i += 1
                    continue

                # --- collect regnos ---
                if current_subject:
                    regs = re.findall(r"\d{8,12}", line)
                    if regs:
                        pdf_records[current_subject].extend(regs)

                    # --- detect totals like "50Total :", "Total : 50", "50 Total" ---
                    m = re.search(r"(\d+)\s*Total", line, re.I)
                    if m:
                        pdf_totals[current_subject] = int(m.group(1))

                i += 1

    # fill missing totals from regnos
    for subj, regs in pdf_records.items():
        if subj not in pdf_totals:
            pdf_totals[subj] = len(set(regs))

    # Compare CSV vs PDF
    csv_sets = {col: set(csv_data[col].dropna().unique()) for col in csv_data.columns}
    pdf_sets = {subj: set(regs) for subj, regs in pdf_records.items()}
    csv_totals = {col: csv_data[col].dropna().nunique() for col in csv_data.columns}

    results = []
    for subject in csv_sets.keys() | pdf_sets.keys():
        common = csv_sets.get(subject, set()) & pdf_sets.get(subject, set())
        only_csv = csv_sets.get(subject, set()) - pdf_sets.get(subject, set())
        only_pdf = pdf_sets.get(subject, set()) - csv_sets.get(subject, set())
        csv_total, pdf_total = csv_totals.get(subject, 0), pdf_totals.get(subject, 0)

        for reg in common:
            results.append({"Subject": subject, "RegNo": reg, "Status": "Match"})
        for reg in only_csv:
            results.append({"Subject": subject, "RegNo": reg, "Status": "Only in CSV"})
        for reg in only_pdf:
            results.append({"Subject": subject, "RegNo": reg, "Status": "Only in PDF"})
        results.append({
            "Subject": subject,
            "RegNo": f"Total ({subject})",
            "CSV_Total": csv_total,
            "PDF_Total": pdf_total,
            "Status": "Match" if csv_total == pdf_total else "Total Mismatch"
        })

    return pd.DataFrame(results)



# -----------------------------
# MAIN
# -----------------------------
def main(csv_file, pdf_file):
    # Auto-detect mode from filename (case-insensitive)
    if "supplementary" in csv_file.lower() or "backlog" in csv_file.lower():
        mode = "Supplementary"
    else:
        mode = "Regular"

    print(f"📂 Detected mode: {mode}")

    if mode == "Regular":
        df_college = generate_college_wise_report(csv_file, pdf_file)
        if df_college is not None:
            def highlight(row):
                if str(row["Status"]).strip().lower() == "match":
                    return ["background-color: lightgreen"] * len(row)
                else:
                    return ["background-color: salmon"] * len(row)

            styled = df_college.style.apply(highlight, axis=1)
            styled.to_html("PSR_CollegeWise.html")

    else:
        df_subject = generate_subject_wise_report(csv_file, pdf_file)
        if df_subject is not None:
            def highlight(row):
                if str(row["Status"]).strip().lower() == "match":
                    return ["background-color: lightgreen"] * len(row)
                else:
                    return ["background-color: salmon"] * len(row)

            styled = df_subject.style.apply(highlight, axis=1)
            styled.to_html("PSR_SubjectWise.html")


print("✅ PSR HTML report generated successfully!")


# Run
main(csv_file, pdf_file)
