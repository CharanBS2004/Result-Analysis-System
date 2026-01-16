from openpyxl.utils import *
from openpyxl.styles import *
import re

def find(ws,string):
    """
    :param ws: worksheet object
    :param string: the string you want to find
    :return: the tuple of coordinate(row,col) of the cell
    """

    for row in range(1,ws.max_row):
        for col in range(1, ws.max_column):
            if ws[get_column_letter(col)+str(row)].value == string:
                return (row,col)
    return (-1,-1)

def lastID(ws,colChar,maxRow):
    """
    :param ws: worksheet object
    :param colChar: column in letter
    :param maxRow: maxRow in Excel
    :return: the last usl No
    """
    currentRow = maxRow
    while ws[colChar+str(currentRow)].value != "USN":
        currentRow -= 1
    else:
        return ws[colChar+str(currentRow-1)].value

def getListOfUslId(ws,colChar,maxRow, initialUslNo=1):
    """
    :param ws: worksheet object
    :param colChar: column in letter
    :param maxRow: maxRow in Excel
    :return: the list of all usl ID
    """
    lastUslId = lastID(ws, colChar, maxRow)
    usl = [f"{n:05}" for n in range(int(initialUslNo), int(lastUslId) + 1)]
    return usl.copy()

def findInCol(ws,colChar,string):
    """
    :param ws: worksheet object
    :param colChar: column in letter in which you want to search for
    :param string: string you want to search
    :return: the row where string is present
    """
    for i in ws[colChar]:
        if i.value == string:
            return i.row

def rowOf(ws,colChar,string):
    """
    :param ws: worksheet object
    :param colChar: column in letter
    :param string: string which you have to search for
    :return: the row where string is present
    """
    row = findInCol(ws,colChar,string)
    return row

def getResultStatus(string):
    pattern = r"Result: ([A-Za-z]+)"
    return re.search(pattern, string).group(1)


def getTermGrade(string):
    pattern = r"Term Grade: ([^\n]+)"
    match = re.search(pattern,string)
    if match:
        return match.group(1)
    else:
        return ""

def bold_row(ws, row):
    for i in range(1,40):
        ws[f"{get_column_letter(i)}{row}"].font = Font(bold=True)

def color_result(ws,column):
    for cell in ws[column]:
        if str(cell.value).lower() == 'fail':
            cell.fill = PatternFill(fill_type='solid', start_color='FF0000', end_color='FF0000')
        elif str(cell.value).lower() == 'absent':
            cell.fill = PatternFill(fill_type='solid', start_color='0000FF', end_color='0000FF')
