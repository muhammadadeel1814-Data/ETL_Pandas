import pandas as pd

# Read Excel file
df = pd.read_excel(
    "DLT Rotation Schedule 2026.xlsx",
    sheet_name="rough",
    header=[0, 1]
)

# Employee information columns
dept_col = ("Department", "Unnamed: 0_level_1")
first_col = ("First Name", "Unnamed: 1_level_1")
last_col = ("Last Name", "Unnamed: 2_level_1")

records = []

# Process each employee
for _, row in df.iterrows():

    department = row[dept_col]
    name = f"{row[first_col]} {row[last_col]}"

    attendance = []

    # Read attendance data
    for col in df.columns[3:]:

        month = pd.to_datetime(col[0])
        day = int(col[1])
        date = month.replace(day=day)

        status = row[col]

        if pd.notna(status):

            if status == "W":
                status = "Work"
            elif status == "L":
                status = "Leave"

            attendance.append({
                "Date": date,
                "Status": status
            })

    if not attendance:
        continue

    # Initialize first attendance range
    start_date = attendance[0]["Date"]
    previous_date = attendance[0]["Date"]
    previous_status = attendance[0]["Status"]

    # Merge consecutive dates with same status
    for item in attendance[1:]:

        current_date = item["Date"]
        current_status = item["Status"]

        if (
            current_date == previous_date + pd.Timedelta(days=1)
            and current_status == previous_status
        ):
            previous_date = current_date

        else:
            records.append({
                "Department": department,
                "Name": name,
                "Start Date": start_date.date(),
                "End Date": previous_date.date(),
                "Status": previous_status
            })

            start_date = current_date
            previous_date = current_date
            previous_status = current_status

    # Save last attendance range
    records.append({
        "Department": department,
        "Name": name,
        "Start Date": start_date.date(),
        "End Date": previous_date.date(),
        "Status": previous_status
    })

# Create output DataFrame
result = pd.DataFrame(records)

# Save to Excel
result.to_excel(
    "Attendance_Date_Ranges.xlsx",
    index=False
)

print("Attendance ranges exported successfully!")