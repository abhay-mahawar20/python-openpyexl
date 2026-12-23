import os
import shutil
import tempfile
from datetime import datetime

import openpyxl as op


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FILENAME = os.path.join(BASE_DIR, "Student.xlsx")
REPORT_FILENAME = os.path.join(BASE_DIR, "Student_Report.xlsx")
STUDENT_HEADERS = ["ROLLNO", "STUDENE_NAME", "CLASS", "CITY", "EMAIL", "PHONENO"]
SUBJECT_NAMES = ["C", "C++", "Java", "Python", "VB.Net"]
RESULT_HEADERS = [
    "ROLLNO", *SUBJECT_NAMES,
    "TOTAL", "PERCENTAGE", "GRADE",
]
ATTENDANCE_HEADERS = [
    "ROLLNO", "TOTAL_DAYS", "PRESENT_DAYS", "ATTENDANCE_PERCENTAGE",
]


def saveWorkbook():
    target_path = os.path.abspath(FILENAME)
    temp_path = None
    try:
        descriptor, temp_path = tempfile.mkstemp(
            suffix=".xlsx", prefix="Student_", dir=os.path.dirname(target_path)
        )
        os.close(descriptor)
        WB_Main.save(temp_path)
        os.replace(temp_path, target_path)
        return True
    except PermissionError:
        if temp_path and os.path.exists(temp_path):
            os.remove(temp_path)
        print(
            "\nWARNING: Student.xlsx is locked or read-only. "
            "Close Excel and try again."
        )
        return False
    except OSError as error:
        if temp_path and os.path.exists(temp_path):
            os.remove(temp_path)
        print(f"\nERROR: Could not save Student.xlsx: {error}")
        return False


def ensureWorkbookStructure():
    if "Student_info" not in WB_Main.sheetnames:
        WB_Main.create_sheet("Student_info")
    student_sheet = WB_Main["Student_info"]
    if student_sheet.max_row == 1 and student_sheet.max_column == 1:
        student_sheet.append(STUDENT_HEADERS)

    if "RECORD_INFO" not in WB_Main.sheetnames:
        WB_Main.create_sheet("RECORD_INFO")
    record_sheet = WB_Main["RECORD_INFO"]
    if record_sheet.max_row == 1 and record_sheet.max_column == 1:
        record_sheet.append(["RECORD_NO"])

    if "RESULT_INFO" not in WB_Main.sheetnames:
        WB_Main.create_sheet("RESULT_INFO")
    result_sheet = WB_Main["RESULT_INFO"]
    if result_sheet.max_row == 1 and result_sheet.max_column == 1:
        result_sheet.append(RESULT_HEADERS)
    else:
        for column, header in enumerate(RESULT_HEADERS, start=1):
            result_sheet.cell(1, column).value = header

    if "ATTENDANCE_INFO" not in WB_Main.sheetnames:
        WB_Main.create_sheet("ATTENDANCE_INFO")
    attendance_sheet = WB_Main["ATTENDANCE_INFO"]
    if attendance_sheet.max_row == 1 and attendance_sheet.max_column == 1:
        attendance_sheet.append(ATTENDANCE_HEADERS)

    if "SETTINGS" not in WB_Main.sheetnames:
        WB_Main.create_sheet("SETTINGS")
    settings_sheet = WB_Main["SETTINGS"]
    if settings_sheet.max_row == 1 and settings_sheet.max_column == 1:
        settings_sheet.append(["KEY", "VALUE"])
        settings_sheet.append(["BACKUP_FOLDER", "Backups"])

    saveWorkbook()


if os.path.exists(FILENAME):
    WB_Main = op.load_workbook(FILENAME)
else:
    WB_Main = op.Workbook()
    WB_Main.active.title = "Student_info"
    saveWorkbook()

ensureWorkbookStructure()


def autoID():
    ws2 = WB_Main["RECORD_INFO"]
    if ws2.max_row == 1:
        return 1001
    last_id = ws2.cell(row=ws2.max_row, column=1).value
    try:
        return int(last_id) + 1
    except (TypeError, ValueError):
        return 1001


def printPanel(title, lines):
    width = 48
    print("+" + "-" * width + "+")
    print("|" + title.center(width) + "|")
    print("+" + "-" * width + "+")
    for line in lines:
        print("| " + str(line).ljust(width - 2) + " |")
    print("+" + "-" * width + "+")


def clearScreen():
    os.system("cls")


def pause():
    input("\nPress Enter to continue...")


def getStudentRows():
    return list(WB_Main["Student_info"].iter_rows(min_row=2, values_only=True))


def findSheetRow(sheet_name, roll_number):
    sheet = WB_Main[sheet_name]
    for row in range(2, sheet.max_row + 1):
        if str(sheet.cell(row, 1).value).upper() == roll_number.upper():
            return row
    return None


def findStudentRow(roll_number):
    return findSheetRow("Student_info", roll_number)


def safeText(value):
    return "" if value is None else str(value)


def printStudentTable(rows):
    print(f"{'ROLLNO':<12}{'STUDENT NAME':<20}{'CLASS':<12}"
          f"{'CITY':<15}{'EMAIL':<20}{'PHONE':<12}")
    print("-" * 95)
    for row in rows:
        values = [safeText(value) for value in row]
        print(f"{values[0]:<12}{values[1]:<20}{values[2]:<12}"
              f"{values[3]:<15}{values[4]:<20}{values[5]:<12}")


def addDetailModule():
    clearScreen()
    while True:
        try:
            record_count = int(input("How many records to add? -- "))
            if record_count > 0:
                break
            print("Please enter a number greater than 0.")
        except ValueError:
            print("Please enter a valid whole number.")

    for record_number in range(1, record_count + 1):
        new_id = autoID()
        roll_number = "STUD" + str(new_id)
        printPanel("ADD STUDENT RECORD", [
            f"Record {record_number} of {record_count}",
            f"Student Roll Number: {roll_number}",
        ])
        data = [
            roll_number,
            input("Enter Student Name -- "),
            input("Enter Student Class -- "),
            input("Enter Student City -- "),
            input("Enter Student Email -- "),
            input("Enter Student Phone Number -- "),
        ]
        WB_Main["Student_info"].append(data)
        WB_Main["RECORD_INFO"].append([new_id])

    if not saveWorkbook():
        return
    print(f"\n{record_count} record(s) successfully inserted")
    print("\nALL STUDENT FIELDS")
    printStudentTable(getStudentRows())


def showDetailModule():
    clearScreen()
    print("ALL STUDENTS")
    printStudentTable(getStudentRows())


def searchDetailModule():
    clearScreen()
    roll_number = input("Enter Student Roll Number to search -- ").strip()
    row = findStudentRow(roll_number)
    if row is None:
        print("Record not found.")
        return
    values = [WB_Main["Student_info"].cell(row, column).value for column in range(1, 7)]
    printStudentTable([values])


def modifyDetailModule():
    clearScreen()
    roll_number = input("Enter Student Roll Number to modify -- ").strip()
    row = findStudentRow(roll_number)
    if row is None:
        print("Record not found.")
        return

    values = [WB_Main["Student_info"].cell(row, column).value for column in range(1, 7)]
    printStudentTable([values])
    print(
        "What do you want to modify?\n"
        "1. Student Name\n2. Student Class\n3. Student City\n"
        "4. Student Email\n5. Student Phone Number\n6. All Records"
    )
    choice = input("Enter choice -- ").strip()
    fields = {
        "1": (2, "Enter Student Name -- "),
        "2": (3, "Enter Student Class -- "),
        "3": (4, "Enter Student City -- "),
        "4": (5, "Enter Student Email -- "),
        "5": (6, "Enter Student Phone Number -- "),
    }

    if choice in fields:
        column, prompt = fields[choice]
        WB_Main["Student_info"].cell(row, column).value = input(prompt)
    elif choice == "6":
        for column, prompt in [
            (2, "Enter Student Name -- "),
            (3, "Enter Student Class -- "),
            (4, "Enter Student City -- "),
            (5, "Enter Student Email -- "),
            (6, "Enter Student Phone Number -- "),
        ]:
            WB_Main["Student_info"].cell(row, column).value = input(prompt)
    else:
        print("Invalid choice.")
        return

    if not saveWorkbook():
        return
    print("\nData successfully modified")


def deleteMatchingRows(sheet_name, roll_number):
    sheet = WB_Main[sheet_name]
    for row in range(sheet.max_row, 1, -1):
        if str(sheet.cell(row, 1).value).upper() == roll_number.upper():
            sheet.delete_rows(row)


def deleteRecordModule():
    clearScreen()
    roll_number = input("Enter Student Roll Number to Delete -- ").strip()
    row = findStudentRow(roll_number)
    if row is None:
        print("Record not found.")
        return

    values = [WB_Main["Student_info"].cell(row, column).value for column in range(1, 7)]
    printStudentTable([values])
    confirm = input("Delete this record? (Y/N) -- ").strip().lower()
    if confirm != "y":
        print("Delete cancelled.")
        return

    WB_Main["Student_info"].delete_rows(row)
    deleteMatchingRows("RESULT_INFO", roll_number)
    deleteMatchingRows("ATTENDANCE_INFO", roll_number)
    if not saveWorkbook():
        return
    print("\nData successfully deleted")


def getRollNumber(prompt="Enter Student Roll Number -- "):
    roll_number = input(prompt).strip()
    if findStudentRow(roll_number) is None:
        print("Student record not found.")
        return None
    return roll_number.upper()


def getScore(subject_name):
    while True:
        try:
            score = float(input(f"Enter {subject_name} marks (0-100) -- "))
            if 0 <= score <= 100:
                return score
            print("Marks must be between 0 and 100.")
        except ValueError:
            print("Please enter a valid number.")


def calculateGrade(percentage):
    if percentage >= 90:
        return "A+"
    if percentage >= 80:
        return "A"
    if percentage >= 70:
        return "B"
    if percentage >= 60:
        return "C"
    if percentage >= 50:
        return "D"
    return "F"


def resultManagementModule():
    clearScreen()
    roll_number = getRollNumber("Enter Student Roll Number for result -- ")
    if roll_number is None:
        return

    scores = [getScore(subject_name) for subject_name in SUBJECT_NAMES]
    total = sum(scores)
    percentage = total / 5
    grade = calculateGrade(percentage)
    values = [roll_number] + scores + [total, percentage, grade]
    row = findSheetRow("RESULT_INFO", roll_number)
    result_sheet = WB_Main["RESULT_INFO"]
    if row is None:
        result_sheet.append(values)
    else:
        for column, value in enumerate(values, start=1):
            result_sheet.cell(row, column).value = value
    if not saveWorkbook():
        return
    print(f"\nResult saved: Total {total}, Percentage {percentage:.2f}%, Grade {grade}")


def attendanceManagementModule():
    clearScreen()
    roll_number = getRollNumber("Enter Student Roll Number for attendance -- ")
    if roll_number is None:
        return

    while True:
        try:
            total_days = int(input("Enter total working days -- "))
            present_days = int(input("Enter present days -- "))
            if total_days <= 0 or present_days < 0 or present_days > total_days:
                print("Present days must be between 0 and total working days.")
                continue
            break
        except ValueError:
            print("Please enter valid whole numbers.")

    attendance_percentage = (present_days / total_days) * 100
    values = [roll_number, total_days, present_days, attendance_percentage]
    row = findSheetRow("ATTENDANCE_INFO", roll_number)
    attendance_sheet = WB_Main["ATTENDANCE_INFO"]
    if row is None:
        attendance_sheet.append(values)
    else:
        for column, value in enumerate(values, start=1):
            attendance_sheet.cell(row, column).value = value
    if not saveWorkbook():
        return
    print(f"\nAttendance saved: {attendance_percentage:.2f}%")


def calculatePercentageGradeModule():
    clearScreen()
    result_sheet = WB_Main["RESULT_INFO"]
    updated = 0
    for row in range(2, result_sheet.max_row + 1):
        scores = [
            result_sheet.cell(row, column).value
            for column in range(2, 7)
        ]
        if not all(value is not None for value in scores):
            continue
        try:
            numeric_scores = [float(value) for value in scores]
        except (TypeError, ValueError):
            continue
        total = sum(numeric_scores)
        percentage = total / 5
        result_sheet.cell(row, 7).value = total
        result_sheet.cell(row, 8).value = percentage
        result_sheet.cell(row, 9).value = calculateGrade(percentage)
        updated += 1
    if not saveWorkbook():
        return
    print(f"Calculated percentage and grade for {updated} result(s).")


def topperListModule():
    clearScreen()
    result_sheet = WB_Main["RESULT_INFO"]
    results = []
    for row in range(2, result_sheet.max_row + 1):
        roll_number = result_sheet.cell(row, 1).value
        try:
            percentage = float(result_sheet.cell(row, 8).value)
        except (TypeError, ValueError):
            continue
        results.append((percentage, safeText(roll_number)))

    results.sort(reverse=True)
    print("TOPPER LIST")
    print(f"{'RANK':<8}{'ROLLNO':<14}{'PERCENTAGE':<12}")
    print("-" * 34)
    for rank, (percentage, roll_number) in enumerate(results[:10], start=1):
        print(f"{rank:<8}{roll_number:<14}{percentage:<12.2f}")
    if not results:
        print("No result data available.")


def classWiseReportModule():
    clearScreen()
    student_class = input("Enter class to report -- ").strip().lower()
    rows = [
        row for row in getStudentRows()
        if safeText(row[2]).strip().lower() == student_class
    ]
    print(f"CLASS-WISE REPORT: {student_class.upper()}")
    if rows:
        printStudentTable(rows)
    else:
        print("No students found for this class.")


def showStatisticsModule():
    clearScreen()
    rows = getStudentRows()
    class_counts = {}
    city_counts = {}
    for row in rows:
        student_class = safeText(row[2]).strip()
        city = safeText(row[3]).strip()
        if student_class:
            class_counts[student_class] = class_counts.get(student_class, 0) + 1
        if city:
            city_counts[city] = city_counts.get(city, 0) + 1

    printPanel("STUDENT STATISTICS", [
        f"Total Students: {len(rows)}",
        f"Classes: {len(class_counts)}",
        f"Cities: {len(city_counts)}",
    ])
    print("\nStudents by Class")
    for student_class, count in sorted(class_counts.items()):
        print(f"{student_class:<20} {count}")
    print("\nStudents by City")
    for city, count in sorted(city_counts.items()):
        print(f"{city:<20} {count}")


def generateMarksheetModule():
    clearScreen()
    roll_number = getRollNumber("Enter Student Roll Number for marksheet -- ")
    if roll_number is None:
        return
    student_row = findStudentRow(roll_number)
    result_row = findSheetRow("RESULT_INFO", roll_number)
    if result_row is None:
        print("Result not found for this student.")
        return

    student_sheet = WB_Main["Student_info"]
    result_sheet = WB_Main["RESULT_INFO"]
    name = student_sheet.cell(student_row, 2).value
    student_class = student_sheet.cell(student_row, 3).value
    print("=" * 42)
    print("STUDENT MARKSHEET".center(42))
    print("=" * 42)
    print(f"Roll No: {roll_number}")
    print(f"Name: {safeText(name)}")
    print(f"Class: {safeText(student_class)}")
    print("-" * 42)
    for subject_number, subject_name in enumerate(SUBJECT_NAMES, start=1):
        print(
            f"{subject_name}: "
            f"{result_sheet.cell(result_row, subject_number + 1).value}"
        )
    print("-" * 42)
    print(f"Total: {result_sheet.cell(result_row, 7).value}")
    print(f"Percentage: {result_sheet.cell(result_row, 8).value}")
    print(f"Grade: {result_sheet.cell(result_row, 9).value}")
    print("=" * 42)


def exportExcelReportModule():
    clearScreen()
    report = op.Workbook()
    report.remove(report.active)
    for sheet_name in ["Student_info", "RESULT_INFO", "ATTENDANCE_INFO"]:
        source = WB_Main[sheet_name]
        target = report.create_sheet(sheet_name)
        for row in source.iter_rows(values_only=True):
            target.append(list(row))
    report.save(REPORT_FILENAME)
    print(f"Excel report generated: {os.path.abspath(REPORT_FILENAME)}")


def getSetting(key, default=""):
    settings = WB_Main["SETTINGS"]
    for row in range(2, settings.max_row + 1):
        if str(settings.cell(row, 1).value).upper() == key.upper():
            return safeText(settings.cell(row, 2).value)
    return default


def setSetting(key, value):
    settings = WB_Main["SETTINGS"]
    for row in range(2, settings.max_row + 1):
        if str(settings.cell(row, 1).value).upper() == key.upper():
            settings.cell(row, 2).value = value
            return saveWorkbook()
    settings.append([key, value])
    return saveWorkbook()


def backupDataModule():
    clearScreen()
    backup_folder = getSetting("BACKUP_FOLDER", "Backups")
    os.makedirs(backup_folder, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_name = f"Student_Backup_{timestamp}.xlsx"
    backup_path = os.path.join(backup_folder, backup_name)
    shutil.copy2(FILENAME, backup_path)
    print(f"Backup created: {os.path.abspath(backup_path)}")


def adminSettingsModule():
    clearScreen()
    print("ADMIN SETTINGS")
    print(f"1. Backup folder: {getSetting('BACKUP_FOLDER', 'Backups')}")
    choice = input("Press 1 to change backup folder, any other key to exit -- ").strip()
    if choice == "1":
        folder = input("Enter backup folder path -- ").strip()
        if folder:
            if setSetting("BACKUP_FOLDER", folder):
                print("Backup folder updated.")
        else:
            print("Folder cannot be empty.")


def printMainMenu():
    print("=" * 40)
    print("STUDENT MANAGEMENT SYSTEM".center(40))
    print("=" * 40)
    print()
    print("  1.  Add New Student")
    print("  2.  View All Students")
    print("  3.  Search Student")
    print("  4.  Update Student")
    print("  5.  Delete Student")
    print()
    print("  6.  Student Result Management")
    print("  7.  Attendance Management")
    print("  8.  Calculate Percentage & Grade")
    print()
    print("  9.  Topper List")
    print("  10. Class-wise Student Report")
    print("  11. Show Statistics")
    print("  12. Generate Student Marksheet")
    print()
    print("  13. Export Excel Report")
    print("  14. Backup Data")
    print("  15. Admin Settings")
    print()
    print("  0.  Exit")
    print()
    print("=" * 40)


def MainModule():
    actions = {
        "1": addDetailModule,
        "2": showDetailModule,
        "3": searchDetailModule,
        "4": modifyDetailModule,
        "5": deleteRecordModule,
        "6": resultManagementModule,
        "7": attendanceManagementModule,
        "8": calculatePercentageGradeModule,
        "9": topperListModule,
        "10": classWiseReportModule,
        "11": showStatisticsModule,
        "12": generateMarksheetModule,
        "13": exportExcelReportModule,
        "14": backupDataModule,
        "15": adminSettingsModule,
    }

    while True:
        clearScreen()
        printMainMenu()
        choice = input("Enter Your Choice: ").strip()
        if choice == "0":
            print("Thank you!")
            return
        action = actions.get(choice)
        if action is None:
            print("Invalid choice.")
        else:
            action()
        pause()


MainModule()
