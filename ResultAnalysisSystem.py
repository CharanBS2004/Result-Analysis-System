from openpyxl import *
from openpyxl.utils import *
from openpyxl.styles import *
import pandas as pd
import modules
import tkinter as tk
from tkinter import filedialog, messagebox


def Analyse(fileLocation):

    wb = load_workbook(fileLocation)
    ws = wb["Sheet2"]
    initialUslNo =  f"{int(spinbox.get()):05d}"
    uslInitRow, uslCol = modules.find(ws, initialUslNo)
    uslColChar = get_column_letter(uslCol)
    maxRow = ws.max_row

    totalUslId = modules.getListOfUslId(ws, uslColChar, maxRow, initialUslNo=initialUslNo)
    # print(f"Total of {len(totalUslId)} found.....")

    ws2 = wb["Sheet1"]
    courseRow, courseCol = modules.find(ws2, "Course Code")
    subjectCodeAndName = {}
    while ws2[get_column_letter(courseCol) + str(courseRow + 1)].value != None:
        subjectCodeAndName.update({ws2[get_column_letter(courseCol) + str(courseRow + 1)].value: ws2[
            get_column_letter(courseCol + 1) + str(courseRow + 1)].value})
        courseRow += 1

    Table = pd.DataFrame(columns=["Ref No", "USL no", "Name", "USN", "SGPA", "CGPA", "Result", "Term Grade"] + list(
        subjectCodeAndName.keys()) + ["Total"])

    for id in totalUslId:
        dfRowIndex = len(Table)
        refNo = modules.rowOf(ws, uslColChar, id)
        Table.loc[dfRowIndex, "Ref No"] = refNo
        Table.loc[dfRowIndex, "USL no"] = id
        Table.loc[dfRowIndex, "Name"] = ws[uslColChar + str(refNo + 2)].value
        Table.loc[dfRowIndex, "USN"] = ws[get_column_letter(uslCol + 1) + str(refNo + 1)].value
        Table.loc[dfRowIndex, "SGPA"] = ws[get_column_letter(uslCol + 1) + str(refNo + 5)].value
        Table.loc[dfRowIndex, "CGPA"] = ws[get_column_letter(uslCol + 1) + str(refNo + 6)].value if ws[
            get_column_letter(uslCol + 1) + str(refNo + 6)].value else 0
        Table.loc[dfRowIndex, "Result"] = modules.getResultStatus(ws[get_column_letter(uslCol) + str(refNo + 7)].value)
        Table.loc[dfRowIndex, "Term Grade"] = modules.getTermGrade(ws[get_column_letter(uslCol) + str(refNo + 9)].value)

        tempRow = refNo + 7
        #tempCol = uslCol + 3 # (for older version)
        tempCol = uslCol + 4 # for newer version
        while ws[get_column_letter(tempCol) + str(refNo)].value != "Total":
            subject = ws[get_column_letter(tempCol) + str(refNo)].value
            marks = [ws[get_column_letter(tempCol) + str(tempRow)].value,
                     ws[get_column_letter(tempCol) + str(tempRow + 3)].value]
            tempCol += 1
            if subject != None:
                if marks[0] == None:
                    Table.loc[dfRowIndex, subject] = [0, marks[1]]
                else:
                    Table.loc[dfRowIndex, subject] = marks
        Table.loc[dfRowIndex, "Total"] = ws[get_column_letter(tempCol) + str(tempRow)].value

    lastStudentIndex = len(Table) - 1

    Table.loc[len(Table)] = ''
    Table.loc[len(Table)] = ''

    row = len(Table)
    Table.loc[row, ["USN"]] = 'Number of students appeared'
    totalStudentAppeared = sum(
        [1 for n in Table.loc[:lastStudentIndex, "Result"].tolist() if pd.notna(n) and n.lower() in ["pass", "fail"]])
    Table.loc[row, ["CGPA"]] = totalStudentAppeared
    for sub in subjectCodeAndName.keys():
        Table.loc[row, [sub]] = sum([1 for n in Table.loc[:lastStudentIndex, sub].tolist() if
                                     type(n) == type([]) and n[1].lower() in ["pass", "fail"]])

    row = len(Table)
    Table.loc[row, ["USN"]] = 'PASS'
    totalPass = sum(
        [1 for n in Table.loc[:lastStudentIndex, "Result"].tolist() if pd.notna(n) and n.lower() in ["pass"]])
    Table.loc[row, ["CGPA"]] = totalPass
    for sub in subjectCodeAndName.keys():
        Table.loc[row, [sub]] = sum(
            [1 for n in Table.loc[:lastStudentIndex, sub].tolist() if type(n) == type([]) and n[1].lower() in ["pass"]])

    row = len(Table)
    Table.loc[row, ["USN"]] = 'FAIL'
    totalFail = sum(
        [1 for n in Table.loc[:lastStudentIndex, "Result"].tolist() if pd.notna(n) and n.lower() in ["fail"]])
    Table.loc[row, ["CGPA"]] = totalFail
    for sub in subjectCodeAndName.keys():
        Table.loc[row, [sub]] = sum(
            [1 for n in Table.loc[:lastStudentIndex, sub].tolist() if type(n) == type([]) and n[1].lower() in ["fail"]])

    row = len(Table)
    Table.loc[row, ["USN"]] = 'Subject Wise %'
    Table.loc[row, ["CGPA"]] = round((Table.loc[row - 2, "CGPA"] / Table.loc[row - 3, "CGPA"]) * 100, 2)
    for sub in subjectCodeAndName.keys():
        if Table.loc[row - 3, sub] == 0:
            Table.loc[row, [sub]] = round((Table.loc[row - 2, sub] / 1) * 100, 2)
        else:
            Table.loc[row, [sub]] = round((Table.loc[row - 2, sub] / Table.loc[row - 3, sub]) * 100, 2)

    row = len(Table)
    Table.loc[row, ["USN"]] = 'AVG'
    Table.loc[row, ["Total"]] = round(
        sum([n for n in Table.loc[:lastStudentIndex, "Total"].tolist() if pd.notna(n)]) / sum(
            [1 for n in Table.loc[:lastStudentIndex, "Result"].tolist() if pd.notna(n)]), 2)
    for sub in subjectCodeAndName.keys():
        #Newly added these by giving if ... == 0: to avoid zero division error
        if sum([1 for n in Table.loc[:lastStudentIndex, sub].tolist() if type(n) == type([])]) != 0:
            Table.loc[row, [sub]] = round(sum([int(n[0]) for n in Table.loc[:lastStudentIndex, sub].tolist() if type(n) == type([])]) / sum([1 for n in Table.loc[:lastStudentIndex, sub].tolist() if type(n) == type([])]), 2)
        else:
            Table.loc[row, [sub]] = round(sum([int(n[0]) for n in Table.loc[:lastStudentIndex, sub].tolist() if type(n) == type([])]) / 1, 2)


    row = len(Table)
    Table.loc[row, ["USN"]] = 'MAX'
    Table.loc[row, ["SGPA"]] = float(max([n for n in Table.loc[:lastStudentIndex, "SGPA"].tolist() if pd.notna(n) and n!='-']))
    try:
        Table.loc[row, ["CGPA"]] = float(max([n for n in Table.loc[:lastStudentIndex, "CGPA"].tolist() if pd.notna(n) and n!='-']))
    except:
        Table.loc[row, ["CGPA"]] = "-"
    Table.loc[row, ["Total"]] = float(max([n for n in Table.loc[:lastStudentIndex, "Total"].tolist() if pd.notna(n) and n!='-']))
    for sub in subjectCodeAndName.keys():
        #Newly added these by giving if ... == 0: to avoid zero division error
        if len([n[0] for n in Table.loc[:lastStudentIndex, sub].tolist() if type(n) == type([])]) != 0:
            Table.loc[row, [sub]] = float(max([n[0] for n in Table.loc[:lastStudentIndex, sub].tolist() if type(n) == type([])]))
        else:
            Table.loc[row, [sub]] = float(0)


    row = len(Table)
    Table.loc[row, ["USN"]] = 'MIN'
    Table.loc[row, ["SGPA"]] = float(min([n for n in Table.loc[:lastStudentIndex, "SGPA"].tolist() if pd.notna(n) and n!='-']))
    try:
        Table.loc[row, ["CGPA"]] = float(min([n for n in Table.loc[:lastStudentIndex, "CGPA"].tolist() if pd.notna(n) and n!='-']))
    except:
        Table.loc[row, ["CGPA"]] = "-"
    Table.loc[row, ["Total"]] = float(min([n for n in Table.loc[:lastStudentIndex, "Total"].tolist() if pd.notna(n) and n!='-']))
    for sub in subjectCodeAndName.keys():
        #Newly added these by giving if ... == 0: to avoid zero division error
        if len([n[0] for n in Table.loc[:lastStudentIndex, sub].tolist() if type(n) == type([])]) != 0:
            Table.loc[row, [sub]] = float(min([n[0] for n in Table.loc[:lastStudentIndex, sub].tolist() if type(n) == type([])]))
        else:
            Table.loc[row, [sub]] = float(0)

    # for new Sheet
    reportDetails = Table.iloc[-7:, 8:-1].T
    reportDetails.columns = (Table.iloc[-7:, 3])
    reportDetails = reportDetails.T
    facultyDict = {}
    for i in reportDetails:
        # facultyDict.update({i: input(subjectCodeAndName[i])})
        facultyDict.update({i: ""})


    # facultyDict = {'BBA.2.6 (OEC)': 'a',
    #  'CADSC04': 's',
    #  'CADSC04P': 'd',
    #  'CADSC05': 'f',
    #  'CADSC05P': 'g',
    #  'CADSC06': 'h',
    #  'ENGL04': 'j',
    #  'HINBC03': 'j',
    #  'KAN-L-7.2': 'l',
    #  'PEDSEC03': 'k',
    #  'SANS203': 'j',
    #  'SEC201': 'd',
    #  'URDM204': 'd'}

    reportDetails.rename_axis("Subject", inplace=True)

    facultyHandled = pd.DataFrame.from_dict(facultyDict, orient='index')
    facultyHandled.rename_axis('Subject', inplace=True)
    facultyHandled.columns = ["Faculty Handled"]

    finalTable = pd.merge(facultyHandled, reportDetails.T, left_index=True, right_index=True, how='inner')
    finalTable.rename_axis('Subject', inplace=True)  # Newly added
    finalTable.reset_index(inplace=True)
    finalTable.index += 1
    finalTable.rename_axis("Sl.No", inplace=True)

    finalTable["Subject"] = finalTable.apply(lambda code: subjectCodeAndName[code["Subject"]], axis=1)

    for k, v in subjectCodeAndName.items():
        Table.rename(columns={k: v}, inplace=True)

    wb.create_sheet("Final")
    ws3 = wb["Final"]

    ws3.append(Table.columns.tolist())
    insertRow = 2
    for row in Table.values.tolist():
        insertCol = 1
        for data in row:
            if type(data) == type([]):
                ws3[get_column_letter(insertCol) + str(insertRow)] = int(data[0])
                if data[1].upper() == "FAIL":
                    ws3[get_column_letter(insertCol) + str(insertRow)].fill = PatternFill(fill_type='solid',
                                                                                          start_color='FF0000',
                                                                                          end_color='FF0000')
                elif data[1].upper() == "ABSENT":
                    ws3[get_column_letter(insertCol) + str(insertRow)].fill = PatternFill(fill_type='solid',
                                                                                          start_color='0000FF',
                                                                                          end_color='0000FF')
            else:
                ws3[get_column_letter(insertCol) + str(insertRow)] = data
            insertCol += 1
        insertRow += 1
    modules.bold_row(ws3, 1)

    modules.color_result(ws3, "G")

    wb.create_sheet("Report")
    ws4 = wb["Report"]
    ws4.append([finalTable.index.name] + finalTable.columns.tolist())
    modules.bold_row(ws4, 1)
    for row in list(finalTable.to_records()):
        ws4.append(row.tolist())

    termGradeList = Table.loc[:lastStudentIndex, "Term Grade"].tolist()

    reportDict = {
        "Total No. of Outstanding - O": termGradeList.count("O"),
        "Total No. of A+": termGradeList.count("A+"),
        "Total No. of A": termGradeList.count("A"),
        "Total No. of B+": termGradeList.count("B+"),
        "Total No. of Fail": totalFail,
        "Total No. of Appeared": totalStudentAppeared,
        "Total No. of Absentees": (lastStudentIndex + 1) - totalStudentAppeared,
        "Total No. of Students": lastStudentIndex + 1,
        "Total Passing Percentage": round(totalPass / totalStudentAppeared * 100, 2)
    }

    ws4.append([])
    ws4.append([])
    ws4.append([])
    totalReport = pd.DataFrame.from_dict(reportDict.items())
    totalReport.columns = ["Particulars", "Total"]

    ws4.append([""] + totalReport.columns.tolist())
    modules.bold_row(ws4, ws4.max_row)
    for row in totalReport.values.tolist():
        ws4.append([""] + row)

    wb.save(fileLocation)
    messagebox.showinfo(title="Operation Successfully", message="The Analysis Done Successfully")



def uploadFile():
    global file_path
    file_path = filedialog.askopenfilename()


file_path = ""
window = tk.Tk()
tk.Label(window, text="Result Analysis", font=("Poppins",13, "bold")).pack(pady=10)
uploadButton = tk.Button(window, text="Upload File", command=uploadFile)
uploadButton.pack(pady=10)
spinbox = tk.Spinbox(window, from_=1, to=1000, width=10, state="readonly")
spinbox.pack(pady=10)
runButton = tk.Button(window, text="Run", command=lambda: Analyse(file_path))
runButton.pack(pady=10)

window.mainloop()