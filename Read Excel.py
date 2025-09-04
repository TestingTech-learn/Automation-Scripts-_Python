import pandas as pd


#Load excel
data= pd.read_excel("ProcessDUmpBAMS_IV.xlsx")

#STEP-1 seperate Exam Types
Regular_data =data[data["ExamType"]=="Regular"]
Supplementary_data =data[data["ExamType"]=="Supplementary"]

#STEP-2 List & count The No.of Register Number For Regular and Supplementary
# Unique Regular students
Regular_students =Regular_data ["Student Registration Number"].unique().tolist()
print(f"Total Regular Students: {len(Regular_students)}")
print("Regular Student Register Numbers:", Regular_students)
# Unique Supplementary students
supplementary_students = Supplementary_data["Student Registration Number"].unique().tolist()
print(f"\nTotal Supplementary Students: {len(supplementary_students)}")
print("Supplementary Student Register Numbers:", supplementary_students)

# Regular AB cases
R_AB_students = Regular_data[Regular_data["Process Obtained Grade"] == "AB"]["Student Registration Number"].unique().tolist()
print(f"Total Regular AB Students: {len(R_AB_students)}")
print("Regular AB Register Numbers:", R_AB_students)

# Supplementary AB cases
S_AB_students= Supplementary_data[Supplementary_data["Process Obtained Grade"] == "AB"]["Student Registration Number"].unique().tolist()
print(f"\nTotal Supplementary AB Students: {len(S_AB_students)}")
print("Supplementary AB Register Numbers:", S_AB_students)

#Regular NE Cases
R_NE_students = Regular_data[Regular_data["Process Obtained Grade"] == "NE"]["Student Registration Number"].unique().tolist()
print(f"Total Regular NE Students: {len(R_NE_students)}")
print("Regular NE Register Numbers:", R_NE_students)

#Supplementary NE cases
S_NE_students= Supplementary_data[Supplementary_data["Process Obtained Grade"] == "NE"]["Student Registration Number"].unique().tolist()
print(f"\nTotal Supplementary NE Students: {len(S_NE_students)}")
print("Supplementary NE Register Numbers:", S_NE_students)

#Regular NR Cases
R_NR_students = Regular_data[Regular_data["Process Obtained Grade"] == "NR"]["Student Registration Number"].unique().tolist()
print(f"Total Regular NR Students: {len(R_NR_students)}")
print("Regular NR Register Numbers:", R_NR_students)

#Supplementary NR cases
S_NR_students= Supplementary_data[Supplementary_data["Process Obtained Grade"] == "NR"]["Student Registration Number"].unique().tolist()
print(f"\nTotal Supplementary NR Students: {len(S_NR_students)}")
print("Supplementary NR Register Numbers:", S_NR_students)

