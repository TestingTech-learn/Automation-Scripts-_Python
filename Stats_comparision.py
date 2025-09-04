import re
import pandas as pd
import math

# Master file with 4 sheets
master_file = "Exam_Summary_Report_BNYS.xlsx"

# 4 separate excel files (mapping: sheet → file)
separate_files = {
    "Sheet1": "BNYS Year 2 Part 2_Collegewise_Regular.xlsx",
    "Sheet2": "BNYS Year 2 Part 2_Subjectwise_Regular.xlsx",
    "Sheet3": "BNYS Year 2 Part 2_Collegewise_Backlogxlsx.xlsx",
    "Sheet4": "BNYS Year 2 Part 2_Subjectwise_Backlogxlsx.xlsx"
}

results = []


# ---------------- Normalization Helpers ----------------
def normalize_text_columns(df):
    df = df.copy()

    # Normalize College Name → extract only the numeric code
    if "College Name" in df.columns:
        df["College Name"] = (
            df["College Name"]
            .astype(str)
            .str.upper()
            .apply(lambda x: re.match(r"^\d+", x).group(0) if re.match(r"^\d+", x) else x)
        )

    # Normalize Subject Name → ignore case & strip spaces
    if "Subject Name" in df.columns:
        df["Subject Name"] = (
            df["Subject Name"]
            .astype(str)
            .str.upper()
            .str.strip()
        )

    return df


def normalize_percentages(df):
    df = df.copy()
    for col in df.columns:
        try:
            # Remove % if present and convert to numeric
            df[col] = (
                df[col]
                .astype(str)
                .str.replace("%", "", regex=False)
            )
            df[col] = pd.to_numeric(df[col], errors="coerce")

            # Round to 2 decimals (to handle 83.33 vs 83.34 as equal)
            df[col] = df[col].round(2)

        except (ValueError, TypeError):
            # Skip non-numeric columns
            continue
    return df


def equal_with_tolerance(a, b, tol=0.01):
    """Compare values with numeric tolerance or case-insensitive string match."""
    if pd.isna(a) and pd.isna(b):
        return True
    try:
        return math.isclose(float(a), float(b), abs_tol=tol)
    except Exception:
        return str(a).strip().upper() == str(b).strip().upper()


# ---------------- Main Comparison ----------------
for sheet_name, file_path in separate_files.items():

    # Skip sheets marked with "-" or empty
    if file_path == "-" or file_path.strip() == "":
        print(f"➡ Skipping {sheet_name}")
        continue

    print(f"\n🔎 Comparing {sheet_name} in {master_file} with {file_path}")

    # Load master sheet & separate file
    df_master = pd.read_excel(master_file, sheet_name=sheet_name)
    df_sep = pd.read_excel(file_path)

    # Normalize both
    df_master = normalize_percentages(df_master)
    df_master = normalize_text_columns(df_master)

    df_sep = normalize_percentages(df_sep)
    df_sep = normalize_text_columns(df_sep)

    # Align columns after normalization
    common_cols = list(set(df_master.columns).intersection(set(df_sep.columns)))
    df1 = df_master[common_cols].sort_values(by=common_cols).reset_index(drop=True)
    df2 = df_sep[common_cols].sort_values(by=common_cols).reset_index(drop=True)


    # --- Element-wise comparison with tolerance ---
    if df1.shape == df2.shape:
        comparison = pd.DataFrame(
            [
                [equal_with_tolerance(x, y,tol=0.01) for x, y in zip(row1, row2)]
                for row1, row2 in zip(df1.values, df2.values)
            ],
            columns=df1.columns,
        )
        all_equal = comparison.all().all()
    else:
        all_equal = False

    if all_equal:
        status = '<span style="color:green; font-weight:bold;">✅ MATCH</span>'
        diff_html = ""
    else:
        status = '<span style="color:red; font-weight:bold;">❌ MISMATCH</span>'
        try:
            diff = df1.compare(df2, keep_shape=True, keep_equal=False)

            # Highlight mismatches in HTML
            def highlight_diff(val):
                return 'background-color: #f8d7da; color: #721c24;' if pd.notna(val) else ''

            diff_styled = diff.style.map(highlight_diff)
            diff_html = diff_styled.to_html()

        except Exception as e:
            diff_html = f"<i>Shape mismatch, cannot compare row by row: {e}</i>"

    results.append({
        "Sheet": sheet_name,
        "File": file_path,
        "Status": status,
        "Differences": diff_html
    })


# ---------------- Export to HTML Report ----------------
summary_df = pd.DataFrame(results)

with open("Stats_comparison_report.html", "w", encoding="utf-8") as f:
    f.write("""
    <html>
    <head>
    <style>
        body { font-family: Arial, sans-serif; margin: 20px; }
        h2 { color: #2c3e50; }
        table { border-collapse: collapse; width: 100%; margin-bottom: 20px; }
        th, td { border: 1px solid #ccc; padding: 8px; text-align: left; }
        th { background-color: #f4f4f4; }
        .diff-table th, .diff-table td { font-size: 12px; }
    </style>
    </head>
    <body>
    <h2>Excel Comparison Report</h2>
    """)

    f.write(summary_df[["Sheet", "File", "Status"]].to_html(index=False, escape=False))

    f.write("<h3>Detailed Differences</h3>")
    for r in results:
        if r["Differences"]:
            f.write(f"<h4>{r['Sheet']} vs {r['File']}</h4>")
            f.write(r["Differences"])

    f.write("</body></html>")
