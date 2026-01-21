VERSION 5.00
Object = "{7CAC59E5-B703-4CCF-B326-8B956D962F27}#15.0#0"; "Codejock.ReportControl.v15.0.1.ocx"
Begin VB.Form frm_MasterList 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Check Data"
   ClientHeight    =   8175
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12615
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8175
   ScaleWidth      =   12615
   StartUpPosition =   2  'CenterScreen
   Begin XtremeReportControl.ReportControl wndReportControl 
      Height          =   7005
      Left            =   180
      TabIndex        =   0
      Top             =   495
      Width           =   12285
      _Version        =   983040
      _ExtentX        =   21669
      _ExtentY        =   12356
      _StockProps     =   64
      BorderStyle     =   5
      AllowColumnRemove=   0   'False
   End
   Begin VB.CommandButton cmd_edit 
      Caption         =   "Modify"
      Height          =   360
      Left            =   10770
      TabIndex        =   3
      Top             =   7650
      Width           =   1725
   End
   Begin VB.ComboBox cb_brgy 
      Height          =   315
      Left            =   180
      TabIndex        =   2
      Top             =   120
      Width           =   3270
   End
   Begin VB.CommandButton cmd_generate 
      Caption         =   "Generate"
      Height          =   330
      Left            =   3450
      TabIndex        =   1
      Top             =   105
      Width           =   1230
   End
End
Attribute VB_Name = "frm_MasterList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_edit_Click()

Select Case wndReportControl.FocusedRow.Record.Item(8).Value
    Case "L"
        frm_LAND.Show 0, Me
        frm_LAND.txt_arp.Text = wndReportControl.FocusedRow.Record.Item(2).Value
        Call frm_LAND.txt_arp_LostFocus
    Case "B"
        frm_BUILDING.Show 0, Me
        frm_BUILDING.txt_arp.Text = wndReportControl.FocusedRow.Record.Item(2).Value
        Call frm_BUILDING.txt_arp_LostFocus
    Case "M"
        frm_MACHINERY.Show 0, Me
        frm_MACHINERY.txt_arp.Text = wndReportControl.FocusedRow.Record.Item(2).Value
        Call frm_MACHINERY.txt_arp_LostFocus
End Select

'MsgBox wndReportControl.FocusedRow.Record.Item(2).Value

End Sub

Private Sub cmd_generate_Click()

Dim RS_Loc As ADODB.Recordset
Dim lPin As String
Dim RecordP As ReportRecord
Dim Item As ReportRecordItem

wndReportControl.ClearContent

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_code, tblbarangay.brgy_code" & _
    " FROM tblbarangay INNER JOIN tblmunicipality ON tblbarangay.brgy_lnkctrlno = tblmunicipality.mun_ctrlno" & _
    " WHERE (((tblbarangay.brgy_desc)='" & cb_brgy.Text & "') AND ((tblmunicipality.mun_code)='" & Right(pMask, 2) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then lPin = pMask & "." & RS_Loc("brgy_code")

Set RS_Loc = Nothing

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_area, tblland.lnd_mvalue, tblland.lnd_avalue, tblland.lnd_status" & _
    " FROM tblland LEFT JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblland.lnd_pin) Like '" & lPin & "%'))" & _
    " ORDER BY tblland.lnd_pin", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Loc.EOF
    Set RecordP = wndReportControl.Records.Add()
    Set Item = RecordP.AddItem("")
    RecordP.AddItem (RS_Loc("lnd_pin"))
    RecordP.AddItem (RS_Loc("lnd_arp"))
    RecordP.AddItem (RS_Loc("ownr_name"))
    RecordP.AddItem (Format(RS_Loc("lnd_area"), "###,###,###.00"))
    RecordP.AddItem (Format(RS_Loc("lnd_mvalue"), "##,###,###,###.00"))
    RecordP.AddItem (Format(RS_Loc("lnd_avalue"), "##,###,###,###.00"))
    RecordP.AddItem (RS_Loc("lnd_status"))
    RecordP.AddItem "L"
    
    RS_Loc.MoveNext
Loop

Set RS_Loc = Nothing

'building
Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_area, tblbuilding.b_mvalue, tblbuilding.b_avalue, tblbuilding.b_status" & _
    " FROM tblbuilding INNER JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblbuilding.b_pin) Like '" & lPin & "%'))" & _
    " ORDER BY tblbuilding.b_pin", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Loc.EOF
    Set RecordP = wndReportControl.Records.Add()
    Set Item = RecordP.AddItem("")
    RecordP.AddItem (RS_Loc("b_pin"))
    RecordP.AddItem (RS_Loc("b_arp"))
    RecordP.AddItem (RS_Loc("ownr_name"))
    RecordP.AddItem (Format(RS_Loc("b_area"), "###,###,###.00"))
    RecordP.AddItem (Format(RS_Loc("b_mvalue"), "##,###,###,###.00"))
    RecordP.AddItem (Format(RS_Loc("b_avalue"), "##,###,###,###.00"))
    RecordP.AddItem (RS_Loc("b_status"))
    RecordP.AddItem "B"
    
    RS_Loc.MoveNext
Loop

Set RS_Loc = Nothing

'machinery
Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_mvalue, tblmachinery.m_avalue, tblmachinery.m_status" & _
    " From tblmachinery" & _
    " WHERE (((tblmachinery.m_pin) Like '" & lPin & "%'))" & _
    " ORDER BY tblmachinery.m_pin", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Loc.EOF
    Set RecordP = wndReportControl.Records.Add()
    Set Item = RecordP.AddItem("")
    RecordP.AddItem (RS_Loc("m_pin"))
    RecordP.AddItem (RS_Loc("m_arp"))
    RecordP.AddItem (RS_Loc("m_owner"))
    RecordP.AddItem "" '(Format(RS_Loc("b_area"), "###,###,###.00"))
    RecordP.AddItem (Format(RS_Loc("m_mvalue"), "##,###,###,###.00"))
    RecordP.AddItem (Format(RS_Loc("m_avalue"), "##,###,###,###.00"))
    RecordP.AddItem (RS_Loc("m_status"))
    RecordP.AddItem "M"
    
    RS_Loc.MoveNext
Loop

Set RS_Loc = Nothing

wndReportControl.Populate
wndReportControl.SetCustomDraw xtpCustomBeforeDrawRow
wndReportControl.Redraw
wndReportControl.SetFocus

End Sub

Private Function Get_BldgLoc(pPin As String) As String

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(pPin, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(pPin, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(pPin, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    Get_BldgLoc = RS_Loc("brgy_desc")
End If

Set RS_Loc = Nothing

End Function

Private Function Get_LandLoc(pPin As String) As String

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(pPin, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(pPin, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(pPin, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    Get_LandLoc = RS_Loc("brgy_desc")
End If

Set RS_Loc = Nothing

End Function

Private Sub Command1_Click()
    MsgBox pMask
End Sub

Private Sub Form_Load()

Dim Column As ReportColumn

wndReportControl.PaintManager.ColumnStyle = xtpColumnOffice2003

'Set Column = wndReportControl.Columns.Add(1, "PIN", 300, True)
'Column.TreeColumn = True
'wndReportControl.Columns.Add 2, "Category", 150, True
'Column.Alignment = xtpAlignmentRight
'wndReportControl.Columns.Add 5, "Location", 150, True
'Set Column = wndReportControl.Columns.Add(6, "A-Value", 150, True)
'Column.Alignment = xtpAlignmentRight
'Set Column = wndReportControl.Columns.Add(7, "Status", 60, True)
'Column.Alignment = xtpAlignmentCenter

wndReportControl.Columns.Add 1, "PIN", 250, True
wndReportControl.Columns.Add 2, "TD", 200, True
wndReportControl.Columns.Add 3, "Owner", 350, True
Set Column = wndReportControl.Columns.Add(4, "Area", 150, True)
Column.Alignment = xtpAlignmentRight
Set Column = wndReportControl.Columns.Add(5, "M-Value", 150, True)
Column.Alignment = xtpAlignmentRight
Set Column = wndReportControl.Columns.Add(6, "A-Value", 150, True)
Column.Alignment = xtpAlignmentRight
wndReportControl.Columns.Add 7, "Status", 80, True
wndReportControl.Columns.Add 8, "Kind", 80, True

Call Get_Brgy

End Sub

Private Sub Get_Brgy()

Dim RS_Brgy As ADODB.Recordset

Set RS_Brgy = New ADODB.Recordset
RS_Brgy.Open "SELECT tblmunicipality.mun_code, tblmunicipality.mun_desc, tblbarangay.brgy_desc, tblbarangay.brgy_code" & _
    " FROM tblmunicipality INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " Where (((tblmunicipality.mun_code) = '" & Right(pMask, 2) & "'))" & _
    " ORDER BY tblbarangay.brgy_desc", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Brgy.EOF
    cb_brgy.AddItem RS_Brgy("brgy_desc")
    RS_Brgy.MoveNext
Loop

Set RS_Brgy = Nothing

End Sub

Private Sub wndReportControl_BeforeDrawRow(ByVal Row As XtremeReportControl.IReportRow, ByVal Item As XtremeReportControl.IReportRecordItem, ByVal Metrics As XtremeReportControl.IReportRecordItemMetrics)

If (Row.Index Mod 2 = 0) Then
    Metrics.BackColor = RGB(196, 225, 196)
End If

End Sub
