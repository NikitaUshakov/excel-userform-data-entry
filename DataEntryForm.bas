Attribute VB_Name = "DataEntryForm"
' Form-based data entry for the MasterData table.
' Import this module plus the UserForm (frmDataEntry) into any workbook that has
' a table named "MasterData" with a header row matching FIELD_HEADERS below.

Option Explicit

Public Sub ShowDataEntryForm()
    frmDataEntry.Show
End Sub

' Called by frmDataEntry's Submit button.
' Validates required fields, appends a row to the first empty row of MasterData,
' stamps the EntryTimestamp column, then clears the form for the next record.
Public Sub SubmitRecord(ByVal region As String, ByVal status As String, _
                         ByVal name As String, ByVal contactMethod As String, _
                         ByVal notes As String)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim newRow As ListRow

    If Trim(name) = "" Then
        MsgBox "Name is required.", vbExclamation
        Exit Sub
    End If
    If region = "" Or status = "" Or contactMethod = "" Then
        MsgBox "Region, Status and Contact Method are required.", vbExclamation
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets("MasterData")
    Set tbl = ws.ListObjects("MasterData")

    Set newRow = tbl.ListRows.Add
    With newRow.Range
        .Cells(1, tbl.ListColumns("Region").Index).Value = region
        .Cells(1, tbl.ListColumns("Status").Index).Value = status
        .Cells(1, tbl.ListColumns("Name").Index).Value = name
        .Cells(1, tbl.ListColumns("ContactMethod").Index).Value = contactMethod
        .Cells(1, tbl.ListColumns("Notes").Index).Value = notes
        .Cells(1, tbl.ListColumns("EntryTimestamp").Index).Value = Now
    End With

    MsgBox "Record added.", vbInformation
End Sub
