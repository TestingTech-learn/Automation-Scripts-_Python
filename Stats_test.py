import pandas as pd
# pandas is used to Read Excel

#STEP_1
# Load Excel file
data = pd.read_excel("BNYS_Year2_Part2ProcessDUmp_Jul25 1.xlsx")

#STEP_2
# Separate exam types
Regular_data = data[data["ExamType"] == "Regular"]
Supplementary_data = data[data["ExamType"] == "Supplementary"]

#STEP_3
# List & count The No.of Register Number For Regular and Supplementary
# Unique Regular students
Regular_students =Regular_data ["Student Registration Number"].unique().tolist()
print(f"Total Regular Students: {len(Regular_students)}")
print("Regular Student Register Numbers:", Regular_students)
# Unique Supplementary students
supplementary_students = Supplementary_data["Student Registration Number"].unique().tolist()
print(f"\nTotal Supplementary Students: {len(supplementary_students)}")
print("Supplementary Student Register Numbers:", supplementary_students)

#STEP_4
# Function to classify pass/fail properly
def get_pass_fail(data1,exam_type):
    result = {}
    for Regno,StudentS in data1.groupby("Student Registration Number"):
        Grade = StudentS["Process Obtained Grade"].tolist()
        # rule :1  If any subject is Fail/AB/NR/NE → Fail
        if any(str(Grades).strip().upper() in ["FAIL", "AB", "NR", "NE","NE(AT)"] for Grades in Grade):
            result[Regno] = "Fail"
            continue

        # Step 2: Filter Exam_Subject = "Exam Row" and Exam Type = "Ep"
        exam_ep_rows = StudentS[
            (StudentS["Exam_Subject Row"].str.upper() == "EXAM ROW") &
            (StudentS["Exam Type_Row"].str.upper() == "EP")
            ]
        # Step 3: Calculate percentage from Exam+Ep rows only
        exam_ep_marks = exam_ep_rows["Process Obtained Marks"].sum()
        exam_ep_max = exam_ep_rows["Process Maximum Marks"].sum()
        exam_ep_percentage = (exam_ep_marks / exam_ep_max) * 100 if exam_ep_max > 0 else 0

        #Step4: Final classification
        if exam_type.upper() == "SUPPLEMENTARY":
            # Supplementary → no First Class/Distinction, only Pass
            result[Regno] = "Pass"
        else:
            if exam_ep_percentage >= 75:
                result[Regno] = "Distinction"
            elif exam_ep_percentage >= 65:
                result[Regno] = "First Class"
            else:
                result[Regno] = "Pass"
    return result
#STEP_5
# Define the case types we want to track
case_types = ["AB", "NE", "NR","NE(AT)"]

#STEP_6
# Prepare a list for the summary report
College_wise_summary_data_regular = []
Subject_wise_summary_data_regular = []
College_wise_summary_data_Supplementary = []
Subject_wise_summary_data_Supplementary = []
#STEP-7
# Function to collect case details
def collect_cases(exam_type, newdata):

    df = newdata.copy()
    df["Process Obtained Grade"] = df["Process Obtained Grade"].astype(str).str.strip().str.upper()
    # Get AB, NR, NE students first
    AB_students = set(newdata[newdata["Process Obtained Grade"] == "AB"]["Student Registration Number"].unique())
    NR_students = set(newdata[newdata["Process Obtained Grade"] == "NR"]["Student Registration Number"].unique())
    NE_students = set(newdata[newdata["Process Obtained Grade"] == "NE"]["Student Registration Number"].unique())
    NE_AT_Students= set(newdata[newdata["Process Obtained Grade"] =="NE(AT)"]["Student Registration Number"].unique())
    # Combine them into one exclusion list
    exclude_students = AB_students | NR_students | NE_students|NE_AT_Students

    # classification should be a dict: {regno: "Pass"/"Fail"/"First Class"/"Distinction"}
    classification = get_pass_fail(df,exam_type)


    pass_students = [reg for reg, res in classification.items() if res == "Pass"]
    fail_students = [reg for reg, res in classification.items() if res == "Fail"]
    Fail_Students = [reg for reg in fail_students if reg not in exclude_students]

    if exam_type == "Regular":
     first_class_students = [reg for reg, res in classification.items() if res == "First Class"]
     distinction_students = [reg for reg, res in classification.items() if res == "Distinction"]
    else:
      first_class_students = []
      distinction_students = []
    if exam_type == "Supplementary":
     return pass_students, Fail_Students
    else:
     return pass_students, Fail_Students, first_class_students, distinction_students
#Step_8
# calculate College_wise Stats For Regular/Supplementary
def calculate_pass_percentage_by_college(exam_type, newdata, pass_students, Fail_Students,first_class_students=None,distinction_students=None,case_types=None):
    global summary_data

    # Normalize grades
    df = newdata.copy()
    df["Process Obtained Grade"] = (df["Process Obtained Grade"].astype(str).str.strip().str.upper() )
    first_class_students = first_class_students or []
    distinction_students = distinction_students or []
    case_types = case_types or []
    case_types_set = {c.strip().upper() for c in case_types}

    # Step 1: Filter only Subject Rows
    subject_rows = df[df["Exam_Subject Row"] == "Subject Row"]

    # Step 2: accumulator for overall totals
    overall_grand_total = 0
    overall_pass_total = 0
    overall_fail_total = 0
    overall_appeared_total = 0
    overall_case_union_total = 0
    Overall_firstclass_total = 0
    Overall_distinction_total = 0
    Overall_passed_total = 0

    # Step 3: College-wise grouping
    for (collegecode,Collgename), college_group in subject_rows.groupby(["CollegeCode","CollegeName"]):
        CollegeName=f"{collegecode} - {Collgename}"
        reg_to_grades = {
            reg: set(rows["Process Obtained Grade"].tolist())
            for reg, rows in college_group.groupby("Student Registration Number")
        }

        appeared_students = set()
        case_type_only_students = set()

        for reg, grades in reg_to_grades.items():
            # Rule 1: If NE or NR present anywhere → student goes only to CaseTypes
            if "NE" in grades or "NR" in grades or "AB" in grades or "NE(AT)" in grades :
                case_type_only_students.add(reg)
            else:

                appeared_students.add(reg)

        # Step 4: Pass/Fail split among Appeared
        pass_list_collegewise = [reg for reg in appeared_students if reg in pass_students]
        fail_list_collegewise = [reg for reg in appeared_students if reg in Fail_Students]
        pass_count, fail_count = len(pass_list_collegewise), len(fail_list_collegewise)

        if exam_type == "Regular":
            firstclass_list_collegewise = [reg for reg in appeared_students if reg in first_class_students]
            distinction_list_collegewise = [reg for reg in appeared_students if reg in distinction_students]
            first_class_count = len(firstclass_list_collegewise)
            distinction_count = len(distinction_list_collegewise)
        else:
            first_class_count = 0
            distinction_count = 0

        Total_pass_count = pass_count + first_class_count + distinction_count
        appeared_collegewise = len(appeared_students)

        #Step 6:College_wise pass Percentage
        pass_percentage_collegewise = (Total_pass_count / appeared_collegewise * 100) if appeared_collegewise > 0 else 0.0

        # Step 6: Store Results
        # AB,NE,NR,NE(AT) Mentioned as Case - Case Counts
        case_counts = {}
        case_students_union = set()
        for case in case_types_set:
            regs = {r for r, g in reg_to_grades.items() if case in g} & case_type_only_students
            if regs:
                cnt = len(regs)
                case_counts[case] = cnt
                case_students_union |= regs

        case_count = len(case_students_union)
        #  Grand Total(sum of pass + fail + case types only)
        grand_total = Total_pass_count + fail_count + case_count

        # Step 7: Add to overall Totals
        overall_grand_total += grand_total
        overall_pass_total +=pass_count
        overall_fail_total += fail_count
        overall_appeared_total += appeared_collegewise
        overall_case_union_total += case_count
        Overall_firstclass_total+=first_class_count
        Overall_distinction_total+=distinction_count
        Overall_passed_total+=Total_pass_count

        college_summary = {
            "College Name": CollegeName,
            "Grand Total":grand_total ,
            "AB/NR/NE": case_count,
            "Total Appeared": appeared_collegewise,
            "Distinction Count": distinction_count,
            "First Class":first_class_count ,
            "Pass Count": pass_count,
            "Total Pass":Total_pass_count ,
            "Total Fail": fail_count,
            "Pass %": f"{pass_percentage_collegewise:.2f}%"
        }
        if exam_type == "Regular":
            College_wise_summary_data_regular.append(college_summary)
        elif exam_type == "Supplementary":
            College_wise_summary_data_Supplementary.append(college_summary)

    # --- after processing all colleges, append overall summary ---
    total_appeared = overall_pass_total + overall_fail_total
    overall_pass_percentage = (overall_pass_total / total_appeared * 100) if total_appeared > 0 else 0.0

    overall_summary = {
            "College Name": "GRAND TOTAL",
            "Grand Total": overall_grand_total,
            "AB/NR/NE": overall_case_union_total,
            "Total Appeared": overall_appeared_total,
            "Distinction Count": Overall_distinction_total,
            "First Class": Overall_firstclass_total,
            "Pass Count": overall_pass_total,
            "Total Pass": Overall_passed_total,
            "Total Fail": overall_fail_total,
            "Pass %": f"{overall_pass_percentage:.2f}%"
        }
    if exam_type == "Regular":
        College_wise_summary_data_regular.append(overall_summary)
    elif exam_type == "Supplementary":
        College_wise_summary_data_Supplementary.append(overall_summary)

pass_students_regular, Fail_students_regular,first_class_students_regular,distinction_regular= collect_cases("Regular", Regular_data)
supp_exam_series = "JUL-25"  #  put the series you want here
Supplementary_data_filtered = Supplementary_data[Supplementary_data["EnrollmentExamSessionName"] == supp_exam_series]
pass_students_supp, Fail_students_supp= collect_cases("Supplementary", Supplementary_data_filtered)

# Step_9
def calculate_pass_percentage_by_subject(exam_type, newdata, case_types):
 global summary_data
 # Track overall totals
 total_pass = 0
 total_fail = 0
 total_appeared = 0
 total_case = 0
 total_grand = 0

# Group By Subject Name
 for subject, group in newdata.groupby("Subject Name"):
     pass_regs, fail_regs = set(), set()
     excluded_regs = {c: set() for c in case_types}

     for regno, stu_rows in group.groupby("Student Registration Number"):
         # get grades and convert NaN to "NA"
         grades = stu_rows.set_index("Exam Type_Row")["Process Obtained Grade"].fillna("NA").astype(str).to_dict()

         p1 = grades.get("Paper 1", "NA")
         p2 = grades.get("Paper 2", "NA")
         if "Practical Exam Final" in grades:
             final = grades.get("Practical Exam Final", "NA")
         else:
             final = grades.get("Theory Exam Final", "NA")

         # ---- CASE TYPES ----
         if any(g in case_types for g in [p1, p2, final]):
             for g in [p1, p2, final]:
                 if g in case_types:
                     excluded_regs[g].add(str(regno))
             continue

         # ---- PAPER LOGIC ----
         if p1 != "NA" and p2 != "NA":
             if "Fail" in [p1, p2]:
                 fail_regs.add(str(regno))
             elif p1 == "Pass" and p2 == "Pass":
                 # ✅ Check EP row if P1 & P2 are Pass
                 ep_rows = stu_rows[(stu_rows["Exam Type_Row"] == "EP") &
                                    (stu_rows["Subject Name"] == subject)]
                 if not ep_rows.empty:
                     ep_grade = ep_rows["Process Obtained Grade"].iloc[0]
                     if ep_grade == "Pass":
                         pass_regs.add(str(regno))
                     elif ep_grade == "Fail":
                         fail_regs.add(str(regno))
                     else:
                         pass_regs.add(str(regno))  # fallback
                 else:
                     pass_regs.add(str(regno))  # no EP row → default Pass
         else:
             # ---- Only one paper exists ----
             paper = p1 if p1 != "NA" else p2
             if paper == "Pass":
                 # ✅ Check EP row if single paper Pass
                 ep_rows = stu_rows[(stu_rows["Exam Type_Row"] == "EP") &
                                    (stu_rows["Subject Name"] == subject)]
                 if not ep_rows.empty:
                     ep_grade = ep_rows["Process Obtained Grade"].iloc[0]
                     if ep_grade == "Pass":
                         pass_regs.add(str(regno))
                     elif ep_grade == "Fail":
                         fail_regs.add(str(regno))
                     else:
                         pass_regs.add(str(regno))  # fallback
                 else:
                     pass_regs.add(str(regno))
             elif paper == "Fail":
                 fail_regs.add(str(regno))
             elif paper == "NA":
                 # ---- If no valid paper → use Final ----
                 if final == "Pass":
                     ep_rows = stu_rows[(stu_rows["Exam Type_Row"] == "EP") &
                                        (stu_rows["Subject Name"] == subject)]
                     if not ep_rows.empty:
                         ep_grade = ep_rows["Process Obtained Grade"].iloc[0]
                         if ep_grade == "Pass":
                             pass_regs.add(str(regno))
                         elif ep_grade == "Fail":
                             fail_regs.add(str(regno))
                         else:
                             pass_regs.add(str(regno))  # fallback
                     else:
                         pass_regs.add(str(regno))
                 elif final == "Fail":
                     fail_regs.add(str(regno))

         # ---- If both papers NA → use Final only ----
         if p1 == "NA" and p2 == "NA":
             if final == "Pass":
                 ep_rows = stu_rows[(stu_rows["Exam Type_Row"] == "EP") &
                                    (stu_rows["Subject Name"] == subject)]
                 if not ep_rows.empty:
                     ep_grade = ep_rows["Process Obtained Grade"].iloc[0]
                     if ep_grade == "Pass":
                         pass_regs.add(str(regno))
                     elif ep_grade == "Fail":
                         fail_regs.add(str(regno))
                     else:
                         pass_regs.add(str(regno))
                 else:
                     pass_regs.add(str(regno))
             elif final == "Fail":
                 fail_regs.add(str(regno))
# Subjectwise
     appeared_Subjectwise = len(pass_regs)+len(fail_regs)  # Only Pass + Fail
     passed_Subjectwise = len(pass_regs)
     Failed_Subjectwise = len(fail_regs)
     total_casewise = sum(len(v) for v in excluded_regs.values())
     # Grand total = Appeared + CaseTypes
     Grand_Total = appeared_Subjectwise + total_casewise
     #  Accumulate overall totals
     total_pass += passed_Subjectwise
     total_fail += Failed_Subjectwise
     total_appeared += appeared_Subjectwise
     total_case += total_casewise
     total_grand += Grand_Total
     pass_percentage_Subjectwise = (passed_Subjectwise / appeared_Subjectwise * 100) if appeared_Subjectwise > 0 else 0
     subject_summary = {
         "Subject Name": subject,
         "Grand Total": Grand_Total,
         "AB/NE/NR": total_casewise,
         "Total Appeared": appeared_Subjectwise,
         "Total Pass": passed_Subjectwise,
         "Total Fail": Failed_Subjectwise,
         "Pass %": f"{pass_percentage_Subjectwise:.2f}%",
     }
     if exam_type == "Regular":
         Subject_wise_summary_data_regular.append(subject_summary)
     elif exam_type == "Supplementary":
         Subject_wise_summary_data_Supplementary.append(subject_summary)

 total_appeared = total_pass + total_fail
 overall_pass_percentage = (total_pass / total_appeared * 100) if total_appeared > 0 else 0.0
 overall_subject_summary = {
    "Subject Name": "GRAND TOTAL",
    "Grand Total": total_grand,
    "AB/NE/NR": total_case,
    "Total Appeared": total_appeared,
    "Total Pass": total_pass,
    "Total Fail": total_fail,
    "Pass %": f"{overall_pass_percentage:.2f}%"
}
 if exam_type == "Regular":
     Subject_wise_summary_data_regular.append(overall_subject_summary)
 elif exam_type == "Supplementary":
     Subject_wise_summary_data_Supplementary.append(overall_subject_summary)

#STEP_8
# Calculate the Pass percentage College/Subject
#regular
calculate_pass_percentage_by_college("Regular", Regular_data, pass_students_regular, Fail_students_regular,first_class_students_regular,distinction_regular, case_types=case_types)
calculate_pass_percentage_by_subject("Regular", Regular_data, case_types)
# Supplementary exam
calculate_pass_percentage_by_college("Supplementary", Supplementary_data_filtered, pass_students_supp,
                                     Fail_students_supp,case_types=case_types)
calculate_pass_percentage_by_subject("Supplementary", Supplementary_data_filtered, case_types)


# STEP_9
# Convert to DataFrame for a clean report
df_regular_college_wise = pd.DataFrame(College_wise_summary_data_regular)
df_regular_subject = pd.DataFrame(Subject_wise_summary_data_regular)
df_supplementary_college_wise = pd.DataFrame(College_wise_summary_data_Supplementary)
df_supplementary_subject = pd.DataFrame(Subject_wise_summary_data_Supplementary)

# STEP_10
# Export to Excel with 4 sheets
output_file = "Exam_Summary_Report_BNYS.xlsx"

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    df_regular_college_wise.to_excel(writer, sheet_name="Sheet1", index=False)
    df_regular_subject.to_excel(writer, sheet_name="Sheet2", index=False)
    df_supplementary_college_wise.to_excel(writer, sheet_name="Sheet3", index=False)
    df_supplementary_subject.to_excel(writer, sheet_name="Sheet4", index=False)

print(f" Report saved successfully as {output_file}")