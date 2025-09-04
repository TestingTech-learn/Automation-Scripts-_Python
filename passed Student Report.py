import pandas as pd

# Load Excel file
data = pd.read_excel("Updated_BPT_Year 4_ProcessDumpJu25 (2).xlsx")

# STEP_1: Separate exam types
Regular_data = data[data["ExamType"] == "Regular"]
Supplementary_data = data[data["ExamType"] == "Supplementary"]

# STEP_2: Function to classify pass/fail properly
def get_pass_fail(data1, exam_type):
    student_result = {}
    subject_pass_map = {}

    for Regno, StudentS in data1.groupby("Student Registration Number"):
        Grade = StudentS["Process Obtained Grade"].tolist()

        # Rule 1: If any subject is Fail/AB/NR/NE/NE(AT) → Fail
        if any(str(g).strip().upper() in ["FAIL", "AB", "NR", "NE", "NE(AT)"] for g in Grade):
            student_result[Regno] = "Fail"
            continue

        if exam_type.upper() == "REGULAR":
            exam_ep_rows = StudentS[
                (StudentS["Exam_Subject Row"].str.upper() == "EXAM ROW") &
                (StudentS["Exam Type_Row"].str.upper() == "EP")
            ]
            exam_ep_marks = exam_ep_rows["Process Obtained Marks"].sum()
            exam_ep_max = exam_ep_rows["Process Maximum Marks"].sum()
            exam_ep_percentage = (exam_ep_marks / exam_ep_max) * 100 if exam_ep_max > 0 else 0

            if exam_ep_percentage >= 75:
                student_result[Regno] = "Distinction"
            elif exam_ep_percentage >= 65:
                student_result[Regno] = "First Class"
            else:
                student_result[Regno] = "Pass"


        elif exam_type.upper() == "SUPPLEMENTARY":

            # ---- Student-wise pass/fail (only Jul-25 rows considered) ----

            for Regno, StudentS in data1.groupby("Student Registration Number"):

                # filter to Jul-25 only

                StudentS = StudentS[

                    StudentS["EnrollmentExamSessionName"].astype(str).str.strip().str.upper() == "JUL-25"

                    ]

                Grade = StudentS["Process Obtained Grade"].tolist()

                if any(str(g).strip().upper() in ["FAIL", "AB", "NR", "NE", "NE(AT)"] for g in Grade):

                    student_result[Regno] = "Fail"

                else:

                    student_result[Regno] = "Pass"

            # ---- Subject-wise passed regnos (Jul-25 only) ----

            subject_pass_rows = data1[

                (data1["Exam_Subject Row"].str.upper() == "SUBJECT ROW") &

                (data1["Exam Type_Row"].str.upper() == "EP") &

                (data1["Process Obtained Grade"].str.upper() == "PASS") &

                (data1["EnrollmentExamSessionName"].astype(str).str.strip().str.upper() == "JUL-25")

                ]

            subject_pass_map = (

                subject_pass_rows.groupby("Subject Name")["Student Registration Number"]

                .apply(lambda x: sorted(set(x)))  # unique & sorted regnos

                .to_dict()

            )

    return student_result, subject_pass_map


# ---- Collect results ----
regular_results, _ = get_pass_fail(Regular_data, "Regular")
supp_results, supp_subject_map = get_pass_fail(Supplementary_data, "Supplementary")

# ------------------ REGULAR CSV ------------------
df_regular = pd.DataFrame(list(regular_results.items()), columns=["RegNo", "Result"])
distinction = df_regular[df_regular["Result"] == "Distinction"]["RegNo"].tolist()
first_class = df_regular[df_regular["Result"] == "First Class"]["RegNo"].tolist()
pass_regular = df_regular[df_regular["Result"] == "Pass"]["RegNo"].tolist()

max_len = max(len(distinction), len(first_class), len(pass_regular))
regular_dict = {
    "Distinction": distinction + [""] * (max_len - len(distinction)),
    "First Class": first_class + [""] * (max_len - len(first_class)),
    "Pass": pass_regular + [""] * (max_len - len(pass_regular)),
}
regular_df = pd.DataFrame(regular_dict)
regular_df.to_csv("regular_classification_grouped.csv", index=False)

# ------------------ SUPPLEMENTARY CSV ------------------
# Convert subject_pass_map → column format
max_len_subj = max(len(regs) for regs in supp_subject_map.values()) if supp_subject_map else 0
supp_dict = {
    subj: regs + [""] * (max_len_subj - len(regs))
    for subj, regs in supp_subject_map.items()
}
supp_df = pd.DataFrame(supp_dict)
supp_df.to_csv("pass_supplementary_subjectwise.csv", index=False)

print("✅ CSVs created:\n - regular_classification_grouped.csv\n - pass_supplementary_subjectwise.csv")
