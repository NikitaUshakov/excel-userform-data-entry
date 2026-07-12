VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDataEntry
   Caption         =   "Add Record"
   ClientHeight    =   3600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4800
   OleObjectBlob   =   "frmDataEntry.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmDataEntry"
Attribute VB_Base = "0{00000000-0000-0000-0000-000000000000}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Controls on this form (add via the VBA IDE toolbox, standard names):
'   cboRegion         ComboBox   RowSource: RegionList named range (or set .List in Initialize)
'   cboStatus         ComboBox   RowSource: StatusList named range
'   txtName           TextBox
'   cboContactMethod  ComboBox   RowSource: ContactMethodList named range
'   dtpEntryDate      TextBox    (native VBA has no date picker; validated as a date string)
'   txtNotes          TextBox    MultiLine
'   btnSubmit         CommandButton  Caption "Add Record"
'   btnClose          CommandButton  Caption "Close"

Option Explicit

Private Sub UserForm_Initialize()
    cboRegion.List = Array("North", "South", "East", "West")
    cboStatus.List = Array("New", "Contacted", "Active", "Closed")
    cboContactMethod.List = Array("Phone", "Email", "SMS", "In Person")
End Sub

Private Sub btnSubmit_Click()
    Call SubmitRecord(cboRegion.Value, cboStatus.Value, txtName.Value, _
                       cboContactMethod.Value, txtNotes.Value)
    ' Clear for the next record instead of closing, per "form-based entry only" requirement.
    txtName.Value = ""
    txtNotes.Value = ""
    cboRegion.Value = ""
    cboStatus.Value = ""
    cboContactMethod.Value = ""
    txtName.SetFocus
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
