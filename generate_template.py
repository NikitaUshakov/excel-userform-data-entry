"""Builds the target workbook: a MasterData table plus an Instructions sheet.

Run this once to produce data_entry_template.xlsx, then in Excel:
1. Alt+F11, File > Import File... > DataEntryForm.bas
2. Insert > UserForm, rename it frmDataEntry, add the controls listed at the
   top of frmDataEntry.frm, then paste that file's code into its code pane
   (a raw .frm can't be imported into a .xlsx-based project directly).
3. Save as .xlsm, add a button on the sheet or ribbon calling
   DataEntryForm.ShowDataEntryForm.
"""

from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo

FIELD_HEADERS = ["Region", "Status", "Name", "ContactMethod", "Notes", "EntryTimestamp"]


def build_workbook() -> Workbook:
    wb = Workbook()

    data_ws = wb.active
    data_ws.title = "MasterData"
    data_ws.append(FIELD_HEADERS)

    table = Table(displayName="MasterData", ref="A1:F1")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showRowStripes=True
    )
    data_ws.add_table(table)
    for col, width in zip("ABCDEF", [12, 12, 20, 16, 30, 20]):
        data_ws.column_dimensions[col].width = width

    instructions_ws = wb.create_sheet("Instructions")
    instructions_ws.append(["Setup"])
    instructions_ws.append(["1. Import DataEntryForm.bas via Alt+F11 > File > Import File."])
    instructions_ws.append(["2. Insert a UserForm named frmDataEntry with the controls listed"])
    instructions_ws.append(["   at the top of frmDataEntry.frm, paste in that file's code."])
    instructions_ws.append(["3. Save as .xlsm, add a button calling DataEntryForm.ShowDataEntryForm."])
    instructions_ws.append(["4. Click the button, fill the form, click Add Record."])
    instructions_ws.column_dimensions["A"].width = 70

    return wb


if __name__ == "__main__":
    build_workbook().save("data_entry_template.xlsx")
    print("wrote data_entry_template.xlsx")
