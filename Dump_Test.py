import pandas as pd

# Load Excel file
data = pd.read_excel("Updated_BPT_Year 4_ProcessDumpJu25.xlsx")

#STEP_1
# Separate exam types
Regular_data = data[data["ExamType"] == "Regular"]
Supplementary_data = data[data["ExamType"] == "Supplementary"]

#STEP-2
# List & count The No.of Register Number For Regular and Supplementary
# Unique Regular students
Regular_students =Regular_data ["Student Registration Number"].unique().tolist()
print(f"Total Regular Students: {len(Regular_students)}")
print("Regular Student Register Numbers:", Regular_students)
# Unique Supplementary students
supplementary_students = Supplementary_data["Student Registration Number"].unique().tolist()
print(f"\nTotal Supplementary Students: {len(supplementary_students)}")
print("Supplementary Student Register Numbers:", supplementary_students)

#STEP_3
# Function to classify pass/fail properly
def get_pass_fail(data1):
    result = {}
    for Regno,StudentS in data1.groupby("Student Registration Number"):
        Grade = StudentS["Process Obtained Grade"].tolist()
        # If any subject is Fail/AB/NR/NE → Fail
        if any(Grades in ["Fail", "AB", "NR", "NE","NE(AT)"] for Grades in Grade):
            result[Regno] = "Fail"
        else:
            result[Regno] = "Pass"

    return result


#STEP_4
# Define the case types we want to track
case_types = ["AB", "NE", "NR","NE(AT)"]

#STEP_5
# Prepare a list for the summary report
summary_data = []

#STEP-6
# Function to collect case details
def collect_cases(exam_type, newdata):
# Get AB, NR, NE students first
    AB_students = set(newdata[newdata["Process Obtained Grade"] == "AB"]["Student Registration Number"].unique())
    NR_students = set(newdata[newdata["Process Obtained Grade"] == "NR"]["Student Registration Number"].unique())
    NE_students = set(newdata[newdata["Process Obtained Grade"] == "NE"]["Student Registration Number"].unique())
    NE_AT_Students= set(newdata[newdata["Process Obtained Grade"] =="NE(AT)"]["Student Registration Number"].unique())


# Combine them into one exclusion list
    exclude_students = AB_students | NR_students | NE_students|NE_AT_Students
    for case in case_types:
        students = set(newdata[newdata["Process Obtained Grade"] == case]["Student Registration Number"].unique().tolist())


        summary_data.append({
            "ExamType": exam_type,
            "CaseType": case,
            "Count": len(students),
            "RegisterNumbers": ", ".join(map(str, students)) if students else "-"
        })

 # Handle final Pass/Fail properly
    classification = get_pass_fail(newdata)

    pass_students = [reg for reg, res in classification.items() if res == "Pass"]
    fail_students = [reg for reg, res in classification.items() if res == "Fail"]
    Fail_Students=[reg for reg in fail_students if reg not in exclude_students]

    summary_data.append({
    "ExamType": exam_type,
    "CaseType": "Pass",
    "Count": len(pass_students),
    "RegisterNumbers": ", ".join(map(str, pass_students)) if pass_students else "-"
    })


    summary_data.append({
    "ExamType": exam_type,
    "CaseType": "Fail",
    "Count": len(Fail_Students),
    "RegisterNumbers": ", ".join(map(str, Fail_Students)) if Fail_Students else "-"
    })

    # Add total students row (unique RegNo in that exam type)
    total_students = set(newdata["Student Registration Number"].unique())
    summary_data.append({
        "ExamType": exam_type,
        "CaseType": "TOTAL STUDENTS",
        "Count": len(total_students),
        "RegisterNumbers": "-"   # not needed here
    })
    return pass_students,fail_students

def calculate_pass_percentage_by_college(exam_type, newdata, pass_students, fail_students, case_types):
    global summary_data

    # Normalize grades
    newdata = newdata.copy()
    newdata["Process Obtained Grade"] = (
        newdata["Process Obtained Grade"].astype(str).str.strip().str.upper()
    )

    case_types_set = {c.strip().upper() for c in case_types}

    # 🔹 Step 1: Filter only Subject Rows
    subject_rows = newdata[newdata["Exam_Subject Row"] == "Subject Row"]

    # accumulator for overall totals
    overall_grand_total = 0
    overall_pass_total = 0
    overall_fail_total = 0
    overall_appeared_total = 0
    overall_case_union_total = 0


    # 🔹 Step 2: College-wise grouping
    for college, college_group in subject_rows.groupby("CollegeName"):

        reg_to_grades = {
            reg: set(rows["Process Obtained Grade"].tolist())
            for reg, rows in college_group.groupby("Student Registration Number")
        }

        appeared_students = set()
        case_type_only_students = set()

        for reg, grades in reg_to_grades.items():
            # Rule 1: If NE or NR present anywhere → student goes only to CaseTypes
            if "NE" in grades or "NR" in grades:
                case_type_only_students.add(reg)
                continue

            # Rule 2: If at least one grade is not in case_types → student Appeared
            if any(g not in case_types_set for g in grades):
                appeared_students.add(reg)
            else:
                # Only case_types (AB/NE(AT)) → case type only
                case_type_only_students.add(reg)

        # 🔹 Step 3: Pass/Fail split among Appeared
        pass_list_collegewise = [reg for reg in appeared_students if reg in pass_students]
        fail_list_collegewise = [reg for reg in appeared_students if reg in fail_students]

        appeared_collegewise = len(appeared_students)
        passed_collegewise = len(pass_list_collegewise)
        pass_count, fail_count = len(pass_list_collegewise), len(fail_list_collegewise)

        pass_percentage_collegewise = (passed_collegewise / appeared_collegewise * 100) if appeared_collegewise > 0 else 0.0


        # === Store Results ===
        # Store Appeared
        case_counts = {}
        case_students_union = set()
        for case in case_types_set:
            regs = {r for r, g in reg_to_grades.items() if case in g} & case_type_only_students
            if regs:
                cnt = len(regs)
                case_counts[case] = cnt
                case_students_union |= regs
                summary_data.append({"ExamType": exam_type, "College": college, "CaseType": case, "Count": cnt})

        case_count = len(case_students_union)


        # === Grand Total === (sum of pass + fail + case types only)
        grand_total = pass_count + fail_count + case_count
        summary_data.append({
            "ExamType": exam_type,
            "College": college,
            "CaseType": "GrandTotal",
            "Count": grand_total
        })
        summary_data.append({
            "ExamType": exam_type,
            "College": college,
            "CaseType": "CaseUnionCount",
            "Count": case_count
        })
        summary_data.append({
            "ExamType": exam_type,
            "College": college,
            "CaseType": "Appeared",
            "Count": appeared_collegewise,
            "RegisterNumbers": "-"
        })
        summary_data.append({
            "ExamType": exam_type,
            "College": college,
            "CaseType": "Pass",
            "Count": passed_collegewise,
            "RegisterNumbers": "-"
        })
        summary_data.append({
            "ExamType": exam_type,
            "College": college,
            "CaseType": "Fail",
            "Count": len(fail_list_collegewise),
            "RegisterNumbers": "-"
        })
        summary_data.append({
            "ExamType": exam_type,
            "College": college,
            "CaseType": "PassPercentage",
            "Appeared": appeared_collegewise,
            "Passed": passed_collegewise,
            "PassPercentage": f"{pass_percentage_collegewise:.2f}%"
        })

         # 🔹 Add to overall
        overall_grand_total += grand_total
        overall_pass_total += passed_collegewise
        overall_fail_total += fail_count
        overall_appeared_total += appeared_collegewise
        overall_case_union_total += case_count

        # 🔹 Step 3: Append only Overall Grand Total
    summary_data.append({
                "ExamType": exam_type,
                "College": "ALL_COLLEGES",
                "CaseType": "OverallGrandTotal",
                "Count": overall_grand_total
            })
    summary_data.append({
        "ExamType": exam_type,
        "College": "ALL_COLLEGES",
        "CaseType": "OverallCaseCount",
        "Count": overall_case_union_total
    })

    summary_data.append({
        "ExamType": exam_type,
        "College": "ALL_COLLEGES",
        "CaseType": "TotalAppeared",
        "Count": overall_appeared_total
    })
    summary_data.append({
        "ExamType": exam_type,
        "College": "ALL_COLLEGES",
        "CaseType": "TotalPass",
        "Count": overall_pass_total
    })
    summary_data.append({
        "ExamType": exam_type,
        "College": "ALL_COLLEGES",
        "CaseType": "TotalFail",
        "Count": overall_fail_total
    })
    # 🔹 Overall Pass Percentage
    total_appeared = overall_pass_total + overall_fail_total
    overall_pass_percentage = (overall_pass_total / total_appeared * 100) if total_appeared > 0 else 0.0

    summary_data.append({
        "ExamType": exam_type,
        "College": "ALL_COLLEGES",
        "CaseType": "OverallPassPercentage",
        "PassPercentage": f"{overall_pass_percentage:.2f}%"
    })

pass_students_regular , Fail_students_regular= collect_cases("Regular", Regular_data)
supp_exam_series = "Jul-25"   # 👈 put the series you want here
Supplementary_data_filtered = Supplementary_data[ Supplementary_data["EnrollmentExamSessionName"] == supp_exam_series]
pass_students_supp, Fail_students_supp = collect_cases("Supplementary", Supplementary_data_filtered)

def calculate_pass_percentage_by_subject(exam_type, newdata, case_types):
 global summary_data
 # Track overall totals
 total_pass = 0
 total_fail = 0
 total_appeared = 0
 total_case = 0
 total_grand = 0
# ✅ Usefull data, not just"Subject Row"
 for subject, group in newdata.groupby("Subject Name"):
     pass_regs, fail_regs = set(), set()
     excluded_regs = {c: set() for c in case_types}

     for regno, stu_rows in group.groupby("Student Registration Number"):
         # get grades and convert NaN to "NA"
         grades = stu_rows.set_index("Exam Type_Row")["Process Obtained Grade"].fillna("NA").astype(str).to_dict()

         p1 = grades.get("Paper 1", "NA")
         p2 = grades.get("Paper 2", "NA")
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
     appeared_Subjectwise = len(pass_regs)+len(fail_regs)  # ✅ Only Pass + Fail
     passed_Subjectwise = len(pass_regs)
     Failed_Subjectwise = len(fail_regs)
     total_casewise = sum(len(v) for v in excluded_regs.values())
     # ✅ Grand total = Appeared + CaseTypes
     Grand_Total = appeared_Subjectwise + total_casewise

     pass_percentage_Subjectwise = (passed_Subjectwise / appeared_Subjectwise * 100) if appeared_Subjectwise > 0 else 0
     # Store Appeared
     summary_data.append({
             "ExamType": exam_type,
             "Subject": subject,
             "CaseType": "Grand_total",
             "Count": Grand_Total,
             "RegisterNumbers": "-"
                         })

     for ctype, regs in excluded_regs.items():
      summary_data.append({
     "ExamType": exam_type,
      "Subject": subject,
     "CaseType": ctype,  # AB / NE / NR etc.
     "Count": len(regs),
     "RegisterNumbers": ",".join(regs) if regs else "-"
})
     # Store Appeared
     summary_data.append({
                "ExamType": exam_type,
                 "Subject": subject,
                 "CaseType": "Appeared",
                 "Count": appeared_Subjectwise,
                 "RegisterNumbers": "-"

           })

     # Store Pass Count
     summary_data.append({
            "ExamType": exam_type,
            "Subject": subject,
            "CaseType": "Pass",
            "Count": passed_Subjectwise,
            "RegisterNumbers": "-"
            })
     # Store Fail Count
     summary_data.append({
          "ExamType": exam_type,
          "Subject": subject,
          "CaseType": "Fail",
          "Count": Failed_Subjectwise ,
          "RegisterNumbers": "-"
      })


    # Store Pass Percentage
     summary_data.append({
        "ExamType": exam_type,
         "Subject": subject,
         "CaseType": "PassPercentage",
         "Appeared": appeared_Subjectwise,
         "Passed": passed_Subjectwise,
          "PassPercentage": f"{pass_percentage_Subjectwise:.2f}%"
    })
     # ✅ Accumulate overall totals
     total_pass += passed_Subjectwise
     total_fail += Failed_Subjectwise
     total_appeared += appeared_Subjectwise
     total_case += total_casewise
     total_grand += Grand_Total
# ✅ After all subjects → store overall totals
 summary_data.append({
        "ExamType": exam_type,
        "Subject": "ALL_SUBJECTS",
        "CaseType": "Total_GrandTotal",
        "Count": total_grand,
        "RegisterNumbers": "-"
    })
 summary_data.append({
     "ExamType": exam_type,
     "Subject": "ALL_SUBJECTS",
     "CaseType": "Total_case",
     "Count": total_case,
     "RegisterNumbers": "-"
 })
 summary_data.append({
     "ExamType": exam_type,
     "Subject": "ALL_SUBJECTS",
     "CaseType": "Total_Appeared",
     "Count": total_appeared,
     "RegisterNumbers": "-"
 })
 summary_data.append({
     "ExamType": exam_type,
     "Subject": "ALL_SUBJECTS",
     "CaseType": "Total_Pass",
     "Count": total_pass,
     "RegisterNumbers": "-"
 })
 summary_data.append({
     "ExamType": exam_type,
     "Subject": "ALL_SUBJECTS",
     "CaseType": "Total_Fail",
     "Count": total_fail,
     "RegisterNumbers": "-"
 })
 total_appeared = total_pass + total_fail
 overall_pass_percentage = (total_pass / total_appeared * 100) if total_appeared > 0 else 0.0

 summary_data.append({
     "ExamType": exam_type,
     "College": "ALL_COLLEGES",
     "CaseType": "OverallPassPercentage",
     "PassPercentage": f"{overall_pass_percentage:.2f}%"
 })
calculate_pass_percentage_by_college("Regular", Regular_data, pass_students_regular,Fail_students_regular,case_types)
calculate_pass_percentage_by_subject("Regular", Regular_data,  case_types)

# Supplementary exam
calculate_pass_percentage_by_college("Supplementary", Supplementary_data_filtered, pass_students_supp,Fail_students_supp,case_types)
calculate_pass_percentage_by_subject("Supplementary", Supplementary_data_filtered, case_types)
#STEP_8
# Convert to DataFrame for a clean report
summary_df = pd.DataFrame(summary_data)

#STEP_9
# Show the summary
print(summary_df)

#STEP_10
# Optionally save to Excel for reporting
summary_df.to_excel("Exam_Summary_Report4.xlsx", index=False)
print("\n✅ Summary Report saved as 'Exam_Summary_Report.xlsx'")




