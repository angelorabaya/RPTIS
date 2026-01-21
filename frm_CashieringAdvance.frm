VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_CashieringAdvance 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Advance Payment"
   ClientHeight    =   3570
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6870
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3570
   ScaleWidth      =   6870
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   330
      Left            =   4185
      TabIndex        =   10
      Top             =   3030
      Width           =   1230
   End
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   330
      Left            =   5415
      TabIndex        =   9
      Top             =   3030
      Width           =   1230
   End
   Begin VB.CommandButton cmd_getprop 
      Caption         =   "Get Properties"
      Height          =   330
      Left            =   4680
      TabIndex        =   4
      Top             =   135
      Width           =   1425
   End
   Begin XtremeSuiteControls.FlatEdit txt_name 
      Height          =   315
      Left            =   855
      TabIndex        =   3
      Top             =   150
      Width           =   3810
      _Version        =   851970
      _ExtentX        =   6720
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
      Locked          =   -1  'True
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_Unpaid 
      Height          =   1725
      Left            =   195
      TabIndex        =   0
      Top             =   840
      Width           =   6465
      _ExtentX        =   11404
      _ExtentY        =   3043
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XtremeSuiteControls.FlatEdit txt_year 
      Height          =   315
      Left            =   855
      TabIndex        =   6
      Top             =   2685
      Width           =   1950
      _Version        =   851970
      _ExtentX        =   3440
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_amount 
      Height          =   315
      Left            =   855
      TabIndex        =   8
      Top             =   3045
      Width           =   1950
      _Version        =   851970
      _ExtentX        =   3440
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Amount"
      Height          =   195
      Left            =   195
      TabIndex        =   7
      Top             =   3090
      Width           =   540
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Year"
      Height          =   195
      Left            =   195
      TabIndex        =   5
      Top             =   2730
      Width           =   330
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Owner"
      Height          =   195
      Left            =   195
      TabIndex        =   2
      Top             =   210
      Width           =   465
   End
   Begin VB.Label Label5 
      BackColor       =   &H00800000&
      Caption         =   "Properties"
      ForeColor       =   &H0080FFFF&
      Height          =   255
      Left            =   195
      TabIndex        =   1
      Top             =   585
      Width           =   6465
   End
End
Attribute VB_Name = "frm_CashieringAdvance"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public pOwnerID As Long
Public pCYear As Long

Private Sub cmd_add_Click()

If fg_Unpaid.TextMatrix(fg_Unpaid.Row, 1) <> "" And Val(txt_year.Text) > Val(pCYear) And txt_amount.Text <> "" And Val(txt_amount.Text) <= Val(fg_Unpaid.TextMatrix(fg_Unpaid.Row, 3)) Then
    If frm_Cashiering.fg_Applied.TextMatrix(1, 1) = "" Then
        frm_Cashiering.fg_Applied.TextMatrix(1, 1) = txt_year.Text
        frm_Cashiering.fg_Applied.TextMatrix(1, 2) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 1)
        frm_Cashiering.fg_Applied.TextMatrix(1, 3) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 2)
        frm_Cashiering.fg_Applied.TextMatrix(1, 4) = txt_amount.Text
        frm_Cashiering.fg_Applied.TextMatrix(1, 5) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 4)
        frm_Cashiering.fg_Applied.TextMatrix(1, 6) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 5)
        'frm_Cashiering.fg_Applied.TextMatrix(1, 7) = ""
        'frm_Cashiering.fg_Applied.TextMatrix(1, 8) = ""
        frm_Cashiering.fg_Applied.TextMatrix(1, 9) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 6)
        frm_Cashiering.fg_Applied.TextMatrix(1, 10) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 7)
    Else
        frm_Cashiering.fg_Applied.AddItem ""
        frm_Cashiering.fg_Applied.TextMatrix(frm_Cashiering.fg_Applied.Rows - 1, 1) = txt_year.Text
        frm_Cashiering.fg_Applied.TextMatrix(frm_Cashiering.fg_Applied.Rows - 1, 2) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 1)
        frm_Cashiering.fg_Applied.TextMatrix(frm_Cashiering.fg_Applied.Rows - 1, 3) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 2)
        frm_Cashiering.fg_Applied.TextMatrix(frm_Cashiering.fg_Applied.Rows - 1, 4) = txt_amount.Text
        frm_Cashiering.fg_Applied.TextMatrix(frm_Cashiering.fg_Applied.Rows - 1, 5) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 4)
        frm_Cashiering.fg_Applied.TextMatrix(frm_Cashiering.fg_Applied.Rows - 1, 6) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 5)
        'frm_Cashiering.fg_Applied.TextMatrix(frm_Cashiering.fg_Applied.Rows - 1, 7) = ""
        'frm_Cashiering.fg_Applied.TextMatrix(frm_Cashiering.fg_Applied.Rows - 1, 8) = ""
        frm_Cashiering.fg_Applied.TextMatrix(frm_Cashiering.fg_Applied.Rows - 1, 9) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 6)
        frm_Cashiering.fg_Applied.TextMatrix(frm_Cashiering.fg_Applied.Rows - 1, 10) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 7)
    End If
    
    Call frm_Cashiering.Get_TotApplied
    
    Unload Me
Else
    MsgBox "Invalid Entries!", vbCritical + vbOKOnly, "Warning"
End If

End Sub

Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub cmd_getprop_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_Building As ADODB.Recordset
Dim RS_Machinery As ADODB.Recordset

'process land
Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_arp, Sum(tbllandladtl.la_avalue) AS atot, tblland.lnd_pin, tblland.lnd_blk, tblland.lnd_lot, Sum(tbllandoidtl.oi_avalue) AS atoti" & _
    " FROM (tblland INNER JOIN tbllandladtl ON tblland.lnd_ctrlno = tbllandladtl.la_lnkctrlno) LEFT JOIN tbllandoidtl ON tblland.lnd_ctrlno = tbllandoidtl.oi_lnkctrlno" & _
    " WHERE (((tblland.lnd_ownerid)=" & pOwnerID & ") AND ((tblland.lnd_status)='A') AND ((tblland.lnd_tax)<>0))" & _
    " GROUP BY tblland.lnd_arp, tblland.lnd_pin, tblland.lnd_blk, tblland.lnd_lot" & _
    " ORDER BY tblland.lnd_arp", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Land.EOF
    If fg_Unpaid.TextMatrix(1, 1) = "" Then
        fg_Unpaid.TextMatrix(1, 1) = RS_Land("lnd_arp")
        fg_Unpaid.TextMatrix(1, 2) = RS_Land("lnd_pin")
        fg_Unpaid.TextMatrix(1, 3) = Format(Round((RS_Land("atot") + IIf(IsNull(RS_Land("atoti")), 0, RS_Land("atoti"))) * 0.02, 2), "#########.00")
        fg_Unpaid.TextMatrix(1, 4) = "Land"
        fg_Unpaid.TextMatrix(1, 5) = Format((RS_Land("atot") + IIf(IsNull(RS_Land("atoti")), 0, RS_Land("atoti"))), "#########.00")
        fg_Unpaid.TextMatrix(1, 6) = "B" & RS_Land("lnd_blk") & " L" & RS_Land("lnd_lot")
        fg_Unpaid.TextMatrix(1, 7) = Get_LandLoc(RS_Land("lnd_pin"))
    Else
        fg_Unpaid.AddItem ""
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 1) = RS_Land("lnd_arp")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 2) = RS_Land("lnd_pin")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 3) = Format(Round((RS_Land("atot") + IIf(IsNull(RS_Land("atoti")), 0, RS_Land("atoti"))) * 0.02, 2), "#########.00")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 4) = "Land"
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 5) = Format((RS_Land("atot") + IIf(IsNull(RS_Land("atoti")), 0, RS_Land("atoti"))), "#########.00")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 6) = "B" & RS_Land("lnd_blk") & " L" & RS_Land("lnd_lot")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 7) = Get_LandLoc(RS_Land("lnd_pin"))
    End If
    
    RS_Land.MoveNext
Loop

'process building
Set RS_Building = New ADODB.Recordset
RS_Building.Open "SELECT tblbuilding.b_arp, tblbuilding.b_pin, Sum(tblbuildingpa.bpa_avalue) AS atot, Sum(tblbuildingcai.bai_avalue) AS atoti" & _
    " FROM (tblbuilding INNER JOIN tblbuildingpa ON tblbuilding.b_ctrlno = tblbuildingpa.bpa_lnkctrlno) LEFT JOIN tblbuildingcai ON tblbuilding.b_ctrlno = tblbuildingcai.bai_lnkctrlno" & _
    " WHERE (((tblbuilding.b_ownerid)=" & pOwnerID & ") AND ((tblbuilding.b_status)='A') AND ((tblbuilding.b_tax)<>0))" & _
    " GROUP BY tblbuilding.b_arp, tblbuilding.b_pin" & _
    " Having (((Sum(tblbuildingpa.bpa_avalue)) <> 0))" & _
    " ORDER BY tblbuilding.b_arp", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Building.EOF
    If fg_Unpaid.TextMatrix(1, 1) = "" Then
        fg_Unpaid.TextMatrix(1, 1) = RS_Building("b_arp")
        fg_Unpaid.TextMatrix(1, 2) = RS_Building("b_pin")
        fg_Unpaid.TextMatrix(1, 3) = Format(Round((RS_Building("atot") + IIf(IsNull(RS_Building("atoti")), 0, RS_Building("atoti"))) * 0.02, 2), "#########.00")
        fg_Unpaid.TextMatrix(1, 4) = "Building"
        fg_Unpaid.TextMatrix(1, 5) = Format((RS_Building("atot") + IIf(IsNull(RS_Building("atoti")), 0, RS_Building("atoti"))), "#########.00")
        fg_Unpaid.TextMatrix(1, 6) = ""
        fg_Unpaid.TextMatrix(1, 7) = Get_BldgLoc(RS_Building("b_pin"))
    Else
        fg_Unpaid.AddItem ""
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 1) = RS_Building("b_arp")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 2) = RS_Building("b_pin")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 3) = Format(Round((RS_Building("atot") + IIf(IsNull(RS_Building("atoti")), 0, RS_Building("atoti"))) * 0.02, 2), "#########.00")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 4) = "Building"
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 5) = Format((RS_Building("atot") + IIf(IsNull(RS_Building("atoti")), 0, RS_Building("atoti"))), "#########.00")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 6) = ""
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 7) = Get_BldgLoc(RS_Building("b_pin"))
    End If
    
    RS_Building.MoveNext
Loop

'process machinery
Set RS_Machinery = New ADODB.Recordset
RS_Machinery.Open "SELECT tblmachinery.m_arp, Sum(tblmachineryPA.mpa_avalue) AS atot, tblmachinery.m_pin" & _
    " FROM (tblmachinery INNER JOIN tblmachineryPA ON tblmachinery.m_ctrlno = tblmachineryPA.mpa_lnkctrlno) INNER JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
    " Where (((tblowner.ownr_ctrlno) = " & pOwnerID & ") And ((tblmachinery.m_tax) <> 0))" & _
    " GROUP BY tblmachinery.m_arp, tblmachinery.m_pin" & _
    " Having (((Sum(tblmachineryPA.mpa_avalue)) <> 0))" & _
    " ORDER BY tblmachinery.m_arp", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Machinery.EOF
    If fg_Unpaid.TextMatrix(1, 1) = "" Then
        fg_Unpaid.TextMatrix(1, 1) = RS_Machinery("m_arp")
        fg_Unpaid.TextMatrix(1, 2) = RS_Machinery("m_pin")
        fg_Unpaid.TextMatrix(1, 3) = Format(Round(RS_Machinery("atot") * 0.02, 2), "#########.00")
        fg_Unpaid.TextMatrix(1, 4) = "Machinery"
        fg_Unpaid.TextMatrix(1, 5) = Format(RS_Machinery("atot"), "#########.00")
        fg_Unpaid.TextMatrix(1, 6) = ""
        fg_Unpaid.TextMatrix(1, 7) = Get_MacLoc(RS_Machinery("m_pin"))
    Else
        fg_Unpaid.AddItem ""
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 1) = RS_Machinery("m_arp")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 2) = RS_Machinery("m_pin")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 3) = Format(Round(RS_Machinery("atot") * 0.02, 2), "#########.00")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 4) = "Machinery"
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 5) = Format(RS_Machinery("atot"), "#########.00")
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 6) = ""
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 7) = Get_MacLoc(RS_Machinery("m_pin"))
    End If
    
    RS_Machinery.MoveNext
Loop

Set RS_Land = Nothing
Set RS_Building = Nothing
Set RS_Machinery = Nothing

End Sub

Private Sub fg_Unpaid_Click()

If fg_Unpaid.TextMatrix(fg_Unpaid.Row, 1) <> "" Then
    txt_amount.Text = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 3)
End If

End Sub

Private Sub Form_Load()
    Call Populate_Grid
    Call Get_MaxYear
End Sub

Private Sub Get_MaxYear()

Dim RS_Chg As ADODB.Recordset

Set RS_Chg = New ADODB.Recordset
RS_Chg.Open "SELECT Max(tblcharges.cg_billyear) AS ymax" & _
    " FROM tblcharges", oCon_Svr, adOpenStatic, adLockReadOnly
    
If Not RS_Chg.EOF Then
    pCYear = RS_Chg("ymax")
    txt_year.Text = RS_Chg("ymax") + 1
End If

Set RS_Chg = Nothing

End Sub

Private Sub Populate_Grid()

fg_Unpaid.Cols = 8
fg_Unpaid.Rows = 2

fg_Unpaid.ColWidth(0) = 200
fg_Unpaid.ColWidth(1) = 1500
fg_Unpaid.ColWidth(2) = 2000
fg_Unpaid.ColWidth(3) = 1500
fg_Unpaid.ColWidth(4) = 1500
fg_Unpaid.ColWidth(5) = 1500
fg_Unpaid.ColWidth(6) = 2500
fg_Unpaid.ColWidth(7) = 3000

fg_Unpaid.TextMatrix(0, 1) = "TD"
fg_Unpaid.TextMatrix(0, 2) = "PIN"
fg_Unpaid.TextMatrix(0, 3) = "Amount"
fg_Unpaid.TextMatrix(0, 4) = "Category"
fg_Unpaid.TextMatrix(0, 5) = "A-Value"
fg_Unpaid.TextMatrix(0, 6) = "Block : Lot"
fg_Unpaid.TextMatrix(0, 7) = "Barangay"

End Sub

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

Private Function Get_MacLoc(pPin As String) As String

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(pPin, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(pPin, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(pPin, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    Get_MacLoc = RS_Loc("brgy_desc")
End If

Set RS_Loc = Nothing

End Function
