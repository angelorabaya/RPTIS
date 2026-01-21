VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_Cashiering 
   Caption         =   "Cashiering Module"
   ClientHeight    =   7155
   ClientLeft      =   60
   ClientTop       =   390
   ClientWidth     =   13260
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7155
   ScaleWidth      =   13260
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_deletecharge 
      Caption         =   "Delete Charge"
      Height          =   270
      Left            =   8490
      TabIndex        =   14
      Top             =   2160
      Width           =   1350
   End
   Begin VB.CommandButton cmd_addcharge 
      Caption         =   "Add Charge"
      Height          =   270
      Left            =   9825
      TabIndex        =   13
      Top             =   2160
      Width           =   1350
   End
   Begin VB.CommandButton cmd_advance 
      Caption         =   "Advance"
      Height          =   270
      Left            =   9705
      TabIndex        =   39
      Top             =   4320
      Width           =   1125
   End
   Begin VB.CommandButton cmd_propowner 
      Caption         =   "Use Property Owner"
      Height          =   330
      Left            =   4365
      TabIndex        =   3
      Top             =   840
      Width           =   1650
   End
   Begin VB.CommandButton cmd_apldedit 
      Caption         =   "Edit"
      Height          =   270
      Left            =   10815
      TabIndex        =   37
      Top             =   4320
      Width           =   1125
   End
   Begin VB.CommandButton cmd_pdel 
      Caption         =   "Delete"
      Height          =   270
      Left            =   10815
      TabIndex        =   36
      Top             =   6015
      Width           =   1125
   End
   Begin VB.CommandButton cmd_remove 
      Caption         =   "Remove"
      Height          =   270
      Left            =   11925
      TabIndex        =   35
      Top             =   4320
      Width           =   1125
   End
   Begin XtremeSuiteControls.FlatEdit txt_ownerid 
      Height          =   345
      Left            =   5340
      TabIndex        =   32
      Top             =   1560
      Visible         =   0   'False
      Width           =   675
      _Version        =   851970
      _ExtentX        =   1191
      _ExtentY        =   609
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_or 
      Height          =   330
      Left            =   870
      TabIndex        =   0
      Top             =   105
      Width           =   3480
      _Version        =   851970
      _ExtentX        =   6138
      _ExtentY        =   582
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin VB.CommandButton cmd_post 
      Caption         =   "POST"
      Height          =   570
      Left            =   10815
      TabIndex        =   16
      Top             =   6345
      Width           =   2235
   End
   Begin VB.CommandButton cmd_padd 
      Caption         =   "Add"
      Height          =   270
      Left            =   11925
      TabIndex        =   15
      Top             =   6015
      Width           =   1125
   End
   Begin VB.CommandButton cmd_pay 
      Caption         =   "Pay Selected Record"
      Height          =   270
      Left            =   11310
      TabIndex        =   12
      Top             =   2160
      Width           =   1755
   End
   Begin VB.CommandButton cmd_getcharges 
      Caption         =   "Get Charges"
      Height          =   270
      Left            =   5400
      TabIndex        =   11
      Top             =   4260
      Width           =   1095
   End
   Begin VB.CommandButton cmd_findtd 
      Caption         =   "Find"
      Height          =   330
      Left            =   4365
      TabIndex        =   6
      Top             =   1560
      Width           =   675
   End
   Begin VB.CommandButton cmd_findpin 
      Caption         =   "Find"
      Height          =   330
      Left            =   4365
      TabIndex        =   8
      Top             =   1920
      Width           =   675
   End
   Begin VB.CommandButton cmd_findowner 
      Caption         =   "Find"
      Height          =   330
      Left            =   4365
      TabIndex        =   10
      Top             =   2280
      Width           =   675
   End
   Begin XtremeSuiteControls.FlatEdit txt_owner 
      Height          =   330
      Left            =   870
      TabIndex        =   9
      Top             =   2280
      Width           =   3480
      _Version        =   851970
      _ExtentX        =   6138
      _ExtentY        =   582
      _StockProps     =   77
      BackColor       =   12640511
      BackColor       =   12640511
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_Owner 
      Height          =   1290
      Left            =   180
      TabIndex        =   20
      Top             =   2970
      Width           =   6315
      _ExtentX        =   11139
      _ExtentY        =   2275
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XtremeSuiteControls.FlatEdit txt_td 
      Height          =   330
      Left            =   870
      TabIndex        =   5
      Top             =   1560
      Width           =   3480
      _Version        =   851970
      _ExtentX        =   6138
      _ExtentY        =   582
      _StockProps     =   77
      BackColor       =   12640511
      BackColor       =   12640511
   End
   Begin XtremeSuiteControls.FlatEdit txt_pin 
      Height          =   330
      Left            =   870
      TabIndex        =   7
      Top             =   1920
      Width           =   3480
      _Version        =   851970
      _ExtentX        =   6138
      _ExtentY        =   582
      _StockProps     =   77
      BackColor       =   12640511
      BackColor       =   12640511
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_Unpaid 
      Height          =   1725
      Left            =   6600
      TabIndex        =   22
      Top             =   435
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_PDetails 
      Height          =   2115
      Left            =   180
      TabIndex        =   24
      Top             =   4830
      Width           =   6315
      _ExtentX        =   11139
      _ExtentY        =   3731
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_Applied 
      Height          =   1620
      Left            =   6600
      TabIndex        =   26
      Top             =   2700
      Width           =   6450
      _ExtentX        =   11377
      _ExtentY        =   2858
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_Payment 
      Height          =   1125
      Left            =   6600
      TabIndex        =   28
      Top             =   4890
      Width           =   6450
      _ExtentX        =   11377
      _ExtentY        =   1984
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XtremeSuiteControls.FlatEdit txt_totcol 
      Height          =   450
      Left            =   6600
      TabIndex        =   34
      Top             =   6465
      Width           =   2670
      _Version        =   851970
      _ExtentX        =   4710
      _ExtentY        =   794
      _StockProps     =   77
      ForeColor       =   8454143
      BackColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   0
      Alignment       =   1
   End
   Begin XtremeSuiteControls.FlatEdit txt_totpay 
      Height          =   360
      Left            =   6600
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   6075
      Width           =   2670
      _Version        =   851970
      _ExtentX        =   4710
      _ExtentY        =   635
      _StockProps     =   77
      ForeColor       =   12648447
      BackColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   0
      Alignment       =   1
      Locked          =   -1  'True
   End
   Begin XtremeSuiteControls.FlatEdit txt_payor 
      Height          =   330
      Left            =   870
      TabIndex        =   2
      Top             =   840
      Width           =   3480
      _Version        =   851970
      _ExtentX        =   6138
      _ExtentY        =   582
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_totunpaid 
      Height          =   270
      Left            =   6600
      TabIndex        =   40
      TabStop         =   0   'False
      Top             =   2160
      Width           =   1605
      _Version        =   851970
      _ExtentX        =   2831
      _ExtentY        =   476
      _StockProps     =   77
      ForeColor       =   12648447
      BackColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   0
      Alignment       =   1
      Locked          =   -1  'True
   End
   Begin XtremeSuiteControls.FlatEdit txt_remarks 
      Height          =   330
      Left            =   870
      TabIndex        =   4
      Top             =   1200
      Width           =   5145
      _Version        =   851970
      _ExtentX        =   9075
      _ExtentY        =   582
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.DateTimePicker txt_date 
      Height          =   330
      Left            =   870
      TabIndex        =   1
      Top             =   465
      Width           =   3480
      _Version        =   851970
      _ExtentX        =   6138
      _ExtentY        =   582
      _StockProps     =   68
      Format          =   1
   End
   Begin XtremeSuiteControls.Label Label10 
      Height          =   195
      Left            =   165
      TabIndex        =   41
      Top             =   1260
      Width           =   630
      _Version        =   851970
      _ExtentX        =   1111
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Remarks"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label9 
      Height          =   195
      Left            =   165
      TabIndex        =   38
      Top             =   900
      Width           =   420
      _Version        =   851970
      _ExtentX        =   741
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Name"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label12 
      Height          =   195
      Left            =   165
      TabIndex        =   31
      Top             =   540
      Width           =   345
      _Version        =   851970
      _ExtentX        =   609
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Date"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label11 
      Height          =   195
      Left            =   165
      TabIndex        =   30
      Top             =   165
      Width           =   630
      _Version        =   851970
      _ExtentX        =   1111
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "O.R. No."
      AutoSize        =   -1  'True
   End
   Begin VB.Label Label8 
      BackColor       =   &H00800000&
      Caption         =   "Payment Mode"
      ForeColor       =   &H0080FFFF&
      Height          =   255
      Left            =   6600
      TabIndex        =   29
      Top             =   4635
      Width           =   6450
   End
   Begin VB.Label Label7 
      BackColor       =   &H00800000&
      Caption         =   "Applied Payment(s)"
      ForeColor       =   &H0080FFFF&
      Height          =   255
      Left            =   6600
      TabIndex        =   27
      Top             =   2460
      Width           =   6450
   End
   Begin VB.Label Label6 
      BackColor       =   &H00800000&
      Caption         =   "Payment Details"
      ForeColor       =   &H0080FFFF&
      Height          =   255
      Left            =   180
      TabIndex        =   25
      Top             =   4575
      Width           =   6315
   End
   Begin VB.Label Label5 
      BackColor       =   &H00800000&
      Caption         =   "Unpaid Charges"
      ForeColor       =   &H0080FFFF&
      Height          =   255
      Left            =   6600
      TabIndex        =   23
      Top             =   180
      Width           =   6465
   End
   Begin VB.Label Label4 
      BackColor       =   &H00800000&
      Caption         =   "Owner Details"
      ForeColor       =   &H0080FFFF&
      Height          =   255
      Left            =   180
      TabIndex        =   21
      Top             =   2715
      Width           =   6315
   End
   Begin XtremeSuiteControls.Label Label3 
      Height          =   195
      Left            =   165
      TabIndex        =   19
      Top             =   2340
      Width           =   465
      _Version        =   851970
      _ExtentX        =   820
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Owner"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label2 
      Height          =   195
      Left            =   165
      TabIndex        =   18
      Top             =   1995
      Width           =   270
      _Version        =   851970
      _ExtentX        =   476
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "PIN"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label1 
      Height          =   195
      Left            =   165
      TabIndex        =   17
      Top             =   1635
      Width           =   225
      _Version        =   851970
      _ExtentX        =   397
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "TD"
      AutoSize        =   -1  'True
   End
End
Attribute VB_Name = "frm_Cashiering"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_addcharge_Click()

If txt_ownerid.Text <> "" Then
    frm_CashieringAddChg.Show 0, Me
    'frm_CashieringAddChg.pOwnerID = txt_ownerid.Text
    'frm_CashieringAddChg.txt_owner.Text = fg_Owner.TextMatrix(fg_Owner.Row, 1)
End If

End Sub

Private Sub cmd_advance_Click()
    If fg_Owner.TextMatrix(fg_Owner.Row, 1) <> "" Then
        frm_CashieringAdvance.pOwnerID = fg_Owner.TextMatrix(fg_Owner.Row, 3)
        frm_CashieringAdvance.txt_name = fg_Owner.TextMatrix(fg_Owner.Row, 1)
        frm_CashieringAdvance.Show 0, Me
    End If
End Sub

Private Sub cmd_apldedit_Click()

If fg_Applied.TextMatrix(fg_Applied.Row, 1) <> "" Then
    frm_CashieringEdit.txt_oamount = fg_Applied.TextMatrix(fg_Applied.Row, 4)
    frm_CashieringEdit.txt_openalty = fg_Applied.TextMatrix(fg_Applied.Row, 7)
    frm_CashieringEdit.txt_orebate = fg_Applied.TextMatrix(fg_Applied.Row, 8)
    frm_CashieringEdit.pPos = fg_Applied.Row
    frm_CashieringEdit.Show 0, Me
End If

End Sub

Private Sub cmd_deletecharge_Click()

Dim RS_Charge As ADODB.Recordset
Dim lans As Long

If Val(fg_Unpaid.TextMatrix(fg_Unpaid.Row, 1)) < 2010 Then
    lans = MsgBox("Delete selected record?", vbInformation + vbYesNo, "Warning!")
    
    If lans = 6 Then
        Set RS_Charge = New ADODB.Recordset
        RS_Charge.Open "DELETE FROM tblcharges" & _
            " WHERE (((tblcharges.cg_billyear)='" & fg_Unpaid.TextMatrix(fg_Unpaid.Row, 1) & "') AND ((tblcharges.cg_arp)='" & fg_Unpaid.TextMatrix(fg_Unpaid.Row, 2) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
    End If
    
    Call cmd_getcharges_Click
Else
    MsgBox "Access Denied!", vbCritical + vbOKOnly, "Warning!"
End If

Set RS_Charge = Nothing

End Sub

Private Sub cmd_findowner_Click()

Dim RS_Owner As ADODB.Recordset

Set RS_Owner = New ADODB.Recordset
RS_Owner.Open "SELECT tblowner.ownr_name, tblowner.ownr_address, tblowner.ownr_ctrlno" & _
    " From tblowner" & _
    " WHERE (((tblowner.ownr_name) Like '" & txt_owner.Text & "%'))" & _
    " ORDER BY tblowner.ownr_name", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Owner.EOF Then
    Set fg_Owner.DataSource = RS_Owner
    Call Owner_Update
Else
    Call Owner_Init
End If

Set RS_Owner = Nothing

End Sub

Private Sub cmd_findpin_Click()

Dim RS_TD As ADODB.Recordset
'Dim RS_Chg As ADODB.Recordset
Dim RS_Owner As ADODB.Recordset
Dim lOwnerid As String
'Dim i As Long

'fg_Unpaid.Clear
'Call Unpaid_Init

lOwnerid = "N"

'land
Set RS_TD = New ADODB.Recordset
RS_TD.Open "SELECT tblland.lnd_pin, tblland.lnd_ownerid" & _
    " From tblland" & _
    " WHERE (((tblland.lnd_pin)='" & txt_pin.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_TD.EOF Then lOwnerid = RS_TD("lnd_ownerid")

Set RS_TD = Nothing

'building
Set RS_TD = New ADODB.Recordset
RS_TD.Open "SELECT tblbuilding.b_pin, tblbuilding.b_ownerid" & _
    " From tblbuilding" & _
    " WHERE (((tblbuilding.b_pin)='" & txt_pin.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_TD.EOF Then lOwnerid = RS_TD("b_ownerid")

Set RS_TD = Nothing

'machinery
Set RS_TD = New ADODB.Recordset
RS_TD.Open "SELECT tblmachinery.m_pin, tblowner.ownr_ctrlno" & _
    " FROM tblmachinery INNER JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
    " WHERE (((tblmachinery.m_pin)='" & txt_pin.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_TD.EOF Then lOwnerid = RS_TD("ownr_ctrlno")

Set RS_TD = Nothing

If lOwnerid <> "N" Then
    txt_ownerid.Text = lOwnerid
    
    Set RS_Owner = New ADODB.Recordset
    RS_Owner.Open "SELECT tblowner.ownr_ctrlno, tblowner.ownr_name, tblowner.ownr_address" & _
        " From tblowner" & _
        " WHERE (((tblowner.ownr_ctrlno)=" & lOwnerid & "))", oCon_Svr, adOpenStatic, adLockReadOnly
    
    If Not RS_Owner.EOF Then
        fg_Owner.TextMatrix(1, 1) = RS_Owner("ownr_name")
        fg_Owner.TextMatrix(1, 2) = RS_Owner("ownr_address")
        fg_Owner.TextMatrix(1, 3) = RS_Owner("ownr_ctrlno")
    End If
    
    Set RS_Owner = Nothing
    
    'Set RS_Chg = New ADODB.Recordset
    'RS_Chg.Open "SELECT charges.cg_billyear, charges.cg_arp, charges.cg_pin, charges.cg_category, cg_amount-cg_runbal AS bal, charges.cg_ownerid, charges.cg_avalue, charges.cg_blklot, charges.cg_location" & _
    '    " From tblcharges" & _
    '    " Where (((cg_amount - cg_runbal) <> 0) And ((tblcharges.cg_ownerid) = " & lOwnerid & "))" & _
    '    " ORDER BY tblcharges.cg_arp", oCon_Svr, adOpenStatic, adLockReadOnly
    
    'i = 1
    'Do While Not RS_Chg.EOF
    '    If fg_Unpaid.TextMatrix(1, 1) = "" Then
    '        fg_Unpaid.TextMatrix(1, 1) = RS_Chg("cg_billyear")
    '        fg_Unpaid.TextMatrix(1, 2) = RS_Chg("cg_arp")
    '        fg_Unpaid.TextMatrix(1, 3) = RS_Chg("cg_pin")
    '        fg_Unpaid.TextMatrix(1, 4) = Format(RS_Chg("bal"), "#########.00")
    '        fg_Unpaid.TextMatrix(1, 5) = RS_Chg("cg_category")
    '        fg_Unpaid.TextMatrix(1, 6) = Format(RS_Chg("cg_avalue"), "#########.00")
    '        fg_Unpaid.TextMatrix(1, 7) = RS_Chg("cg_blklot")
    '        fg_Unpaid.TextMatrix(1, 8) = RS_Chg("cg_location")
    '    Else
    '        fg_Unpaid.AddItem ""
    '        fg_Unpaid.TextMatrix(i, 1) = RS_Chg("cg_billyear")
    '        fg_Unpaid.TextMatrix(i, 2) = RS_Chg("cg_arp")
    '        fg_Unpaid.TextMatrix(i, 3) = RS_Chg("cg_pin")
    '        fg_Unpaid.TextMatrix(i, 4) = Format(RS_Chg("bal"), "#########.00")
    '        fg_Unpaid.TextMatrix(i, 5) = RS_Chg("cg_category")
    '        fg_Unpaid.TextMatrix(i, 6) = Format(RS_Chg("cg_avalue"), "#########.00")
    '        fg_Unpaid.TextMatrix(i, 7) = RS_Chg("cg_blklot")
    '        fg_Unpaid.TextMatrix(i, 8) = RS_Chg("cg_location")
    '    End If
        
    '    i = i + 1
    '    RS_Chg.MoveNext
    'Loop
    
    Call cmd_getcharges_Click
    Call Get_Payments
End If

'Set RS_Chg = Nothing

End Sub

Private Sub cmd_findtd_Click()

Dim RS_TD As ADODB.Recordset
'Dim RS_Chg As ADODB.Recordset
Dim RS_Owner As ADODB.Recordset
Dim lOwnerid As String
'Dim i As Long

'fg_Unpaid.Clear
'Call Unpaid_Init

lOwnerid = "N"

'land
Set RS_TD = New ADODB.Recordset
RS_TD.Open "SELECT tblland.lnd_arp, tblland.lnd_ownerid" & _
    " From tblland" & _
    " WHERE (((tblland.lnd_arp)='" & txt_td.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_TD.EOF Then lOwnerid = RS_TD("lnd_ownerid")

Set RS_TD = Nothing

'building
Set RS_TD = New ADODB.Recordset
RS_TD.Open "SELECT tblbuilding.b_arp, tblbuilding.b_ownerid" & _
    " From tblbuilding" & _
    " WHERE (((tblbuilding.b_arp)='" & txt_td.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_TD.EOF Then lOwnerid = RS_TD("b_ownerid")

Set RS_TD = Nothing

'machinery
Set RS_TD = New ADODB.Recordset
RS_TD.Open "SELECT tblmachinery.m_arp, tblowner.ownr_ctrlno" & _
    " FROM tblmachinery INNER JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
    " WHERE (((tblmachinery.m_arp)='" & txt_td.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_TD.EOF Then lOwnerid = RS_TD("ownr_ctrlno")

Set RS_TD = Nothing

If lOwnerid <> "N" Then
    txt_ownerid.Text = lOwnerid
    
    Set RS_Owner = New ADODB.Recordset
    RS_Owner.Open "SELECT tblowner.ownr_ctrlno, tblowner.ownr_name, tblowner.ownr_address" & _
        " From tblowner" & _
        " WHERE (((tblowner.ownr_ctrlno)=" & lOwnerid & "))", oCon_Svr, adOpenStatic, adLockReadOnly
    
    If Not RS_Owner.EOF Then
        fg_Owner.TextMatrix(1, 1) = RS_Owner("ownr_name")
        fg_Owner.TextMatrix(1, 2) = RS_Owner("ownr_address")
        fg_Owner.TextMatrix(1, 3) = RS_Owner("ownr_ctrlno")
    End If
    
    Set RS_Owner = Nothing
    
    'Set RS_Chg = New ADODB.Recordset
    'RS_Chg.Open "SELECT tblcharges.cg_billyear, tblcharges.cg_arp, tblcharges.cg_pin, tblcharges.cg_category, cg_amount-cg_runbal AS bal, tblcharges.cg_ownerid, tblcharges.cg_avalue, tblcharges.cg_blklot, tblcharges.cg_location" & _
    '    " From tblcharges" & _
    '    " Where (((cg_amount - cg_runbal) <> 0) And ((tblcharges.cg_ownerid) = " & lOwnerid & "))" & _
    '    " ORDER BY tblcharges.cg_arp", oCon_Svr, adOpenStatic, adLockReadOnly
    
    'i = 1
    'Do While Not RS_Chg.EOF
    '    If fg_Unpaid.TextMatrix(1, 1) = "" Then
    '        fg_Unpaid.TextMatrix(1, 1) = RS_Chg("cg_billyear")
    '        fg_Unpaid.TextMatrix(1, 2) = RS_Chg("cg_arp")
    '        fg_Unpaid.TextMatrix(1, 3) = RS_Chg("cg_pin")
    '        fg_Unpaid.TextMatrix(1, 4) = Format(RS_Chg("bal"), "#########.00")
    '        fg_Unpaid.TextMatrix(1, 5) = RS_Chg("cg_category")
    '        fg_Unpaid.TextMatrix(1, 6) = Format(RS_Chg("cg_avalue"), "#########.00")
    '        fg_Unpaid.TextMatrix(1, 7) = RS_Chg("cg_blklot")
    '        fg_Unpaid.TextMatrix(1, 8) = RS_Chg("cg_location")
    '    Else
    '        fg_Unpaid.AddItem ""
    '        fg_Unpaid.TextMatrix(i, 1) = RS_Chg("cg_billyear")
    '        fg_Unpaid.TextMatrix(i, 2) = RS_Chg("cg_arp")
    '        fg_Unpaid.TextMatrix(i, 3) = RS_Chg("cg_pin")
    '        fg_Unpaid.TextMatrix(i, 4) = Format(RS_Chg("bal"), "#########.00")
    '        fg_Unpaid.TextMatrix(i, 5) = RS_Chg("cg_category")
    '        fg_Unpaid.TextMatrix(i, 6) = Format(RS_Chg("cg_avalue"), "#########.00")
    '        fg_Unpaid.TextMatrix(i, 7) = RS_Chg("cg_blklot")
    '        fg_Unpaid.TextMatrix(i, 8) = RS_Chg("cg_location")
    '    End If
        
    '    i = i + 1
    '    RS_Chg.MoveNext
    'Loop
    
    Call cmd_getcharges_Click
    Call Get_Payments
End If

'Set RS_Chg = Nothing

End Sub

Public Sub cmd_getcharges_Click()

Dim RS_Chg As ADODB.Recordset
Dim lTotUnpaid As Currency
'Dim i As Long

If fg_Owner.TextMatrix(1, 1) <> "" Then
    'fg_Unpaid.Clear
    'Call Unpaid_Init
    Call Clear_WOOwner
    
    txt_ownerid.Text = fg_Owner.TextMatrix(fg_Owner.Row, 3)
       
    Set RS_Chg = New ADODB.Recordset
    RS_Chg.Open "SELECT tblcharges.cg_billyear, tblcharges.cg_arp, tblcharges.cg_pin, tblcharges.cg_amount-tblcharges.cg_runbal AS bal, tblcharges.cg_category, tblcharges.cg_avalue, tblcharges.cg_blklot, tblcharges.cg_location" & _
        " From tblcharges" & _
        " Where (((tblcharges.cg_amount - tblcharges.cg_runbal) <> 0) And ((tblcharges.cg_ownerid) = " & fg_Owner.TextMatrix(fg_Owner.Row, 3) & "))" & _
        " ORDER BY tblcharges.cg_billyear desc, tblcharges.cg_arp", oCon_Svr, adOpenStatic, adLockReadOnly
    
    If Not RS_Chg.EOF Then
        Set fg_Unpaid.DataSource = RS_Chg
        Call Unpaid_Update
    Else
        Call Unpaid_Init
    End If
       
    Call Get_TotUnpaid
    Call Get_Payments
    
    fg_Unpaid.Sort = 2
End If

Set RS_Chg = Nothing

End Sub

Private Sub Get_TotUnpaid()

Dim i As Long
Dim ltot As Currency

For i = 1 To (fg_Unpaid.Rows - 1)
    ltot = ltot + Val(fg_Unpaid.TextMatrix(i, 4))
Next

txt_totunpaid.Text = Format(ltot, "###,###,###.00")

End Sub

Private Sub cmd_padd_Click()
    frm_Paytype.Show
    frm_Paytype.txt_amount.Text = Format(Val(Replace(txt_totcol.Text, ",", "")) - Val(Replace(txt_totpay.Text, ",", "")), "#########.00")
End Sub

Private Sub cmd_pay_Click()

If fg_Unpaid.TextMatrix(fg_Unpaid.Row, 1) <> "" And fg_Unpaid.TextMatrix(fg_Unpaid.Row, 0) <> "*" Then
    'fg_Unpaid.TextMatrix(fg_Unpaid.Row, 0) = "*"
    
    If fg_Applied.TextMatrix(1, 1) = "" Then
        fg_Applied.TextMatrix(1, 0) = Space(5) & fg_Unpaid.Row
        fg_Applied.TextMatrix(1, 1) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 1)
        fg_Applied.TextMatrix(1, 2) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 2)
        fg_Applied.TextMatrix(1, 3) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 3)
        fg_Applied.TextMatrix(1, 4) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 4)
        fg_Applied.TextMatrix(1, 5) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 5)
        fg_Applied.TextMatrix(1, 6) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 6)
        fg_Applied.TextMatrix(1, 9) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 7)
        fg_Applied.TextMatrix(1, 10) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 8)
    Else
        fg_Applied.AddItem ""
        fg_Applied.TextMatrix(fg_Applied.Rows - 1, 0) = Space(5) & fg_Unpaid.Row
        fg_Applied.TextMatrix(fg_Applied.Rows - 1, 1) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 1)
        fg_Applied.TextMatrix(fg_Applied.Rows - 1, 2) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 2)
        fg_Applied.TextMatrix(fg_Applied.Rows - 1, 3) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 3)
        fg_Applied.TextMatrix(fg_Applied.Rows - 1, 4) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 4)
        fg_Applied.TextMatrix(fg_Applied.Rows - 1, 5) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 5)
        fg_Applied.TextMatrix(fg_Applied.Rows - 1, 6) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 6)
        fg_Applied.TextMatrix(fg_Applied.Rows - 1, 9) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 7)
        fg_Applied.TextMatrix(fg_Applied.Rows - 1, 10) = fg_Unpaid.TextMatrix(fg_Unpaid.Row, 8)
    End If
    
    If fg_Unpaid.Rows - 1 <> 1 Then
        fg_Unpaid.RemoveItem fg_Unpaid.Row
    Else
        fg_Unpaid.TextMatrix(1, 1) = ""
        fg_Unpaid.TextMatrix(1, 2) = ""
        fg_Unpaid.TextMatrix(1, 3) = ""
        fg_Unpaid.TextMatrix(1, 4) = ""
        fg_Unpaid.TextMatrix(1, 5) = ""
        fg_Unpaid.TextMatrix(1, 6) = ""
        fg_Unpaid.TextMatrix(1, 7) = ""
        fg_Unpaid.TextMatrix(1, 8) = ""
    End If
    
    fg_Applied.Sort = 2
End If

Call Get_TotApplied

End Sub

Public Sub Get_TotApplied()

Dim i As Long
Dim ltot As Currency

For i = 1 To (fg_Applied.Rows - 1)
    ltot = ltot + ((Val(fg_Applied.TextMatrix(i, 4)) + Val(fg_Applied.TextMatrix(i, 7))) - Val(fg_Applied.TextMatrix(i, 8)))
Next

'ltot = ltot - Val(txt_rebate.Text)
'ltot = ltot + Val(txt_penalty.Text)

txt_totcol.Text = Format(ltot, "###,###,###.00")

End Sub

Public Sub Get_TotPay()

Dim i As Long
Dim ltot As Currency

For i = 1 To (fg_Payment.Rows - 1)
    ltot = ltot + Val(fg_Payment.TextMatrix(i, 3))
Next

txt_totpay.Text = Format(ltot, "###,###,###.00")

End Sub

Private Sub cmd_pdel_Click()

If fg_Payment.Rows - 1 > 1 Then
    fg_Payment.RemoveItem fg_Payment.Row
Else
    fg_Payment.TextMatrix(1, 1) = ""
    fg_Payment.TextMatrix(1, 2) = ""
    fg_Payment.TextMatrix(1, 3) = ""
End If

Call Get_TotPay

End Sub

Private Sub cmd_post_Click()

Dim RS_PH As ADODB.Recordset
Dim RS_PDtl As ADODB.Recordset
Dim RS_PMod As ADODB.Recordset
Dim RS_Charge As ADODB.Recordset
Dim RS_Adj As ADODB.Recordset
Dim lOrno As String
Dim i, lans As Long

If txt_or.Text <> "" And txt_payor.Text <> "" And txt_totcol.Text = txt_totpay.Text Then
    lOrno = Format(txt_or.Text, "00000000")
    
    Set RS_PH = New ADODB.Recordset
    RS_PH.Open "SELECT * FROM PmtHdr" & _
        " WHERE (((PmtHdr.phd_orno)='" & lOrno & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    If RS_PH.EOF Then
        RS_PH.AddNew
        RS_PH("phd_date") = Format(txt_date.Value, "mm/dd/yyyy")
        RS_PH("phd_orno") = lOrno 'txt_or.Text
        RS_PH("phd_payor") = StrConv(txt_payor.Text, vbProperCase)
        RS_PH("phd_ownerid") = txt_ownerid.Text
        RS_PH("phd_remarks") = txt_remarks.Text
        RS_PH.Update
                        
        'update detail
        Set RS_PDtl = New ADODB.Recordset
        RS_PDtl.Open "SELECT * FROM tblpmtdtl" & _
            " WHERE (((tblpmtdtl.pdl_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
        
        For i = 1 To fg_Applied.Rows - 1
            RS_PDtl.AddNew
            RS_PDtl("pdl_orno") = lOrno 'txt_or.Text
            RS_PDtl("pdl_year") = fg_Applied.TextMatrix(i, 1)
            RS_PDtl("pdl_td") = fg_Applied.TextMatrix(i, 2)
            RS_PDtl("pdl_pin") = fg_Applied.TextMatrix(i, 3)
            RS_PDtl("pdl_amount") = fg_Applied.TextMatrix(i, 4)
            RS_PDtl("pdl_categ") = fg_Applied.TextMatrix(i, 5)
            RS_PDtl("pdl_avalue") = fg_Applied.TextMatrix(i, 6)
            RS_PDtl("pdl_penalty") = Val(fg_Applied.TextMatrix(i, 7))
            RS_PDtl("pdl_rebate") = Val(fg_Applied.TextMatrix(i, 8))
            RS_PDtl("pdl_blklot") = fg_Applied.TextMatrix(i, 9)
            RS_PDtl("pdl_location") = fg_Applied.TextMatrix(i, 10)
            RS_PDtl.Update
            
            'update runbal
            Set RS_Charge = New ADODB.Recordset
            'RS_Charge.Open "UPDATE tblcharges SET tblcharges.cg_runbal = tblcharges.cg_runbal + " & fg_Applied.TextMatrix(i, 4) & _
            '    " WHERE (((tblcharges.cg_arp)='" & fg_Applied.TextMatrix(i, 2) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            RS_Charge.Open "UPDATE tblcharges SET tblcharges.cg_runbal = tblcharges.cg_runbal + " & fg_Applied.TextMatrix(i, 4) & _
                " WHERE (((tblcharges.cg_billyear)='" & fg_Applied.TextMatrix(i, 1) & "') AND ((tblcharges.cg_arp)='" & fg_Applied.TextMatrix(i, 2) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            
            Set RS_Charge = Nothing
        Next
        
        'update mod
        Set RS_PMod = New ADODB.Recordset
        RS_PMod.Open "SELECT * FROM PmtMod" & _
            " WHERE (((PmtMod.pmd_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
        
        For i = 1 To fg_Payment.Rows - 1
            RS_PMod.AddNew
            RS_PMod("pmd_orno") = lOrno 'txt_or.Text
            RS_PMod("pmd_type") = fg_Payment.TextMatrix(i, 1)
            RS_PMod("pmd_details") = fg_Payment.TextMatrix(i, 2)
            RS_PMod("pmd_amount") = fg_Payment.TextMatrix(i, 3)
            RS_PMod.Update
        Next
        
        'ask if cashier want to print receipt
        lans = MsgBox("Print Receipt?", vbInformation + vbYesNo, "Information!")

        If lans = 6 Then
            Call Print_Receipt
        End If
        
        'add 1 to or no
        txt_or.Text = Val(txt_or.Text) + 1
        txt_payor.Text = ""
        Call Clear_All
    
    Else
        MsgBox "Duplicate O.R.", vbCritical + vbOKOnly, "Warning!"
    End If
Else
    MsgBox "Invalid Entries!", vbCritical + vbOKOnly, "Warning!"
End If

Set RS_Adj = Nothing
Set RS_PMod = Nothing
Set RS_PDtl = Nothing
Set RS_PH = Nothing

txt_or.SetFocus

End Sub

Private Sub Print_Receipt()

Dim xlApp As Excel.Application
Dim xlWB As Excel.Workbook
Dim oSheet As Object
Dim i As Long

Set xlApp = New Excel.Application
xlApp.Visible = False
'xlApp.Visible = True
'Set xlWB = xlApp.Workbooks.Open(App.Path & "\TD5.xls")
'Set oSheet = xlWB.Worksheets(1)
Set xlWB = xlApp.Workbooks.Open(App.Path & "\Reports.xls")
Set oSheet = xlWB.Worksheets(1)

oSheet.Range("E24").Value = Format(txt_date.Value, "MMM dd, yyyy")
oSheet.Range("H27").Value = StrConv(txt_payor.Text, vbProperCase)

oSheet.Range("BH27").Value = Replace(txt_totcol.Text, ",", "")
oSheet.Range("Y46").Value = Replace(txt_totcol.Text, ",", "")
oSheet.Range("BO39").Value = Replace(txt_totcol.Text, ",", "")

'check if cash or check
For i = 1 To (fg_Payment.Rows - 1)
    If fg_Payment.TextMatrix(i, 1) = "Cash" Then
        oSheet.Range("Y42").Value = fg_Payment.TextMatrix(i, 3)
    Else
        oSheet.Range("Y41").Value = fg_Payment.TextMatrix(i, 2)
        oSheet.Range("Y43").Value = fg_Payment.TextMatrix(i, 3)
    End If
Next

'get details
For i = 1 To (fg_Applied.Rows - 1)
    'oSheet.Range("A" & 32 + i).Value = fg_Owner.TextMatrix(fg_Owner.Row, 1)
    'oSheet.Range("Y" & 32 + i).Value = fg_Applied.TextMatrix(i, 2)
    
    oSheet.Range("A" & 32 + i).Value = fg_Owner.TextMatrix(fg_Owner.Row, 1) & " / " & fg_Applied.TextMatrix(i, 10) & " / " & fg_Applied.TextMatrix(i, 9) & " / " & fg_Applied.TextMatrix(i, 2) & " / " & fg_Applied.TextMatrix(i, 5)
    
    oSheet.Range("AM" & 32 + i).Value = fg_Applied.TextMatrix(i, 6)
    oSheet.Range("AR" & 32 + i).Value = fg_Applied.TextMatrix(i, 4)
    oSheet.Range("AY" & 32 + i).Value = fg_Applied.TextMatrix(i, 1)
    oSheet.Range("BE" & 32 + i).Value = fg_Applied.TextMatrix(i, 4)
    oSheet.Range("BJ" & 32 + i).Value = fg_Applied.TextMatrix(i, 7)
    oSheet.Range("BO" & 32 + i).Value = Val(fg_Applied.TextMatrix(i, 7)) + Val(fg_Applied.TextMatrix(i, 4))
Next

'Call xlWB.Save
    'DeleteFile "c:\tdn.xls" 'App.Path & "\tdn.xls"
    'Call xlWB.SaveAs("c:\tdn.xls") 'App.Path & "\tdn.xls")
    'xlWB.Application.Quit
Call xlWB.PrintOut

'xlWB.PrintPreview
Call xlWB.Close(False, False)
Call xlApp.Quit
'xlWB.Application.Quit

Set oSheet = Nothing
Set xlApp = Nothing
Set xlWB = Nothing

    'Set xlApp = New Excel.Application
    'xlApp.Visible = True
    'Set xlWB = xlApp.Workbooks.Open("c:\tdn.xls") 'App.Path & "\tdn.xls")
'Set oSheet = xlWB.Worksheets(1)

    'xlWB.PrintPreview
    'xlWB.Application.Quit

'Set oSheet = Nothing
    'Set xlApp = Nothing
    'Set xlWB = Nothing

End Sub

Private Sub cmd_propowner_Click()

If fg_Owner.TextMatrix(fg_Owner.Row, 1) <> "" Then
    txt_payor.Text = fg_Owner.TextMatrix(fg_Owner.Row, 1)
End If

End Sub

Private Sub cmd_remove_Click()

If fg_Applied.TextMatrix(1, 1) <> "" Then

    If fg_Unpaid.TextMatrix(1, 1) = "" Then
        fg_Unpaid.TextMatrix(1, 1) = fg_Applied.TextMatrix(fg_Applied.Row, 1)
        fg_Unpaid.TextMatrix(1, 2) = fg_Applied.TextMatrix(fg_Applied.Row, 2)
        fg_Unpaid.TextMatrix(1, 3) = fg_Applied.TextMatrix(fg_Applied.Row, 3)
        fg_Unpaid.TextMatrix(1, 4) = fg_Applied.TextMatrix(fg_Applied.Row, 4)
        fg_Unpaid.TextMatrix(1, 5) = fg_Applied.TextMatrix(fg_Applied.Row, 5)
        fg_Unpaid.TextMatrix(1, 6) = fg_Applied.TextMatrix(fg_Applied.Row, 6)
        fg_Unpaid.TextMatrix(1, 7) = fg_Applied.TextMatrix(fg_Applied.Row, 9)
        fg_Unpaid.TextMatrix(1, 8) = fg_Applied.TextMatrix(fg_Applied.Row, 10)
    Else
        fg_Unpaid.AddItem ""
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 1) = fg_Applied.TextMatrix(fg_Applied.Row, 1)
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 2) = fg_Applied.TextMatrix(fg_Applied.Row, 2)
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 3) = fg_Applied.TextMatrix(fg_Applied.Row, 3)
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 4) = fg_Applied.TextMatrix(fg_Applied.Row, 4)
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 5) = fg_Applied.TextMatrix(fg_Applied.Row, 5)
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 6) = fg_Applied.TextMatrix(fg_Applied.Row, 6)
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 7) = fg_Applied.TextMatrix(fg_Applied.Row, 9)
        fg_Unpaid.TextMatrix(fg_Unpaid.Rows - 1, 8) = fg_Applied.TextMatrix(fg_Applied.Row, 10)
    End If
    
    If (fg_Applied.Rows - 1) <> 1 Then
        fg_Applied.RemoveItem fg_Applied.Row
    Else
        fg_Applied.TextMatrix(1, 0) = ""
        fg_Applied.TextMatrix(1, 1) = ""
        fg_Applied.TextMatrix(1, 2) = ""
        fg_Applied.TextMatrix(1, 3) = ""
        fg_Applied.TextMatrix(1, 4) = ""
        fg_Applied.TextMatrix(1, 5) = ""
        fg_Applied.TextMatrix(1, 6) = ""
        fg_Applied.TextMatrix(1, 7) = ""
        fg_Applied.TextMatrix(1, 8) = ""
        fg_Applied.TextMatrix(1, 9) = ""
        fg_Applied.TextMatrix(1, 10) = ""
    End If
    
    fg_Unpaid.Sort = 2
End If

Call Get_TotApplied

End Sub

Private Sub Form_Load()

txt_date.Value = Now()
Call Owner_Init
Call Unpaid_Init
Call Applied_Init
Call Payment_Init
Call PDetails_Init
Call Get_ORNO

End Sub

Private Sub Get_ORNO()

Dim RS_OR As ADODB.Recordset

Set RS_OR = New ADODB.Recordset
RS_OR.Open "SELECT Max(PmtHdr.phd_orno) AS ref" & _
    " FROM PmtHdr", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_OR.EOF Then
    If Not IsNull(RS_OR("ref")) Then
        txt_or.Text = Val(RS_OR("ref")) + 1
    End If
End If

Set RS_OR = Nothing

End Sub

Private Sub Get_Payments()

Dim RS_Payment As ADODB.Recordset

Set RS_Payment = New ADODB.Recordset
RS_Payment.Open "SELECT PmtHdr.phd_date, PmtHdr.phd_orno, tblowner.ownr_name, tblpmtdtl.pdl_year, tblpmtdtl.pdl_td, tblpmtdtl.pdl_pin, tblpmtdtl.pdl_amount, tblpmtdtl.pdl_categ, tblpmtdtl.pdl_avalue, tblpmtdtl.pdl_penalty, tblpmtdtl.pdl_rebate, PmtHdr.phd_payor, tblpmtdtl.pdl_blklot, tblpmtdtl.pdl_location, PmtHdr.phd_remarks" & _
    " FROM (PmtHdr INNER JOIN tblowner ON PmtHdr.phd_ownerid = tblowner.ownr_ctrlno) INNER JOIN tblpmtdtl ON PmtHdr.phd_orno = tblpmtdtl.pdl_orno" & _
    " Where (((PmtHdr.phd_ownerid) = " & txt_ownerid.Text & "))" & _
    " ORDER BY PmtHdr.phd_date DESC,PmtHdr.phd_ctrlno DESC", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Payment.EOF Then
    Set fg_PDetails.DataSource = RS_Payment
    Call PDetails_Update
Else
    Call PDetails_Init
End If

'Do While Not RS_Payment.EOF
'    If fg_PDetails.TextMatrix(1, 1) = "" Then
'        fg_PDetails.TextMatrix(1, 1) = RS_Payment("phd_date")
'        fg_PDetails.TextMatrix(1, 2) = RS_Payment("phd_orno")
'        fg_PDetails.TextMatrix(1, 3) = RS_Payment("ownr_name")
'        fg_PDetails.TextMatrix(1, 4) = RS_Payment("pdl_year")
'        fg_PDetails.TextMatrix(1, 5) = RS_Payment("pdl_td")
'        fg_PDetails.TextMatrix(1, 6) = RS_Payment("pdl_pin")
'        fg_PDetails.TextMatrix(1, 7) = Format(RS_Payment("pdl_amount"), "#########.00")
'        fg_PDetails.TextMatrix(1, 8) = RS_Payment("pdl_categ")
'        fg_PDetails.TextMatrix(1, 9) = Format(RS_Payment("pdl_avalue"), "#########.00")
'        fg_PDetails.TextMatrix(1, 10) = Format(RS_Payment("pdl_penalty"), "#########.00")
'        fg_PDetails.TextMatrix(1, 11) = Format(RS_Payment("pdl_rebate"), "#########.00")
'        fg_PDetails.TextMatrix(1, 12) = RS_Payment("phd_payor")
'        fg_PDetails.TextMatrix(1, 13) = RS_Payment("pdl_blklot")
'        fg_PDetails.TextMatrix(1, 14) = RS_Payment("pdl_location")
'        fg_PDetails.TextMatrix(1, 15) = IIf(IsNull(RS_Payment("phd_remarks")), "", RS_Payment("phd_remarks"))
'    Else
'        fg_PDetails.AddItem ""
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 1) = RS_Payment("phd_date")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 2) = RS_Payment("phd_orno")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 3) = RS_Payment("ownr_name")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 4) = RS_Payment("pdl_year")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 5) = RS_Payment("pdl_td")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 6) = RS_Payment("pdl_pin")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 7) = Format(RS_Payment("pdl_amount"), "#########.00")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 8) = RS_Payment("pdl_categ")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 9) = Format(RS_Payment("pdl_avalue"), "#########.00")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 10) = Format(RS_Payment("pdl_penalty"), "#########.00")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 11) = Format(RS_Payment("pdl_rebate"), "#########.00")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 12) = RS_Payment("phd_payor")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 13) = RS_Payment("pdl_blklot")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 14) = RS_Payment("pdl_location")
'        fg_PDetails.TextMatrix(fg_PDetails.Rows - 1, 15) = IIf(IsNull(RS_Payment("phd_remarks")), "", RS_Payment("phd_remarks"))
'    End If

'    RS_Payment.MoveNext
'Loop

Set RS_Payment = Nothing

End Sub

Private Sub Clear_All()

fg_Owner.Clear
Call Owner_Init

fg_Unpaid.Clear
Call Unpaid_Init

fg_Applied.Clear
Call Applied_Init

fg_Payment.Clear
Call Payment_Init

fg_PDetails.Clear
Call PDetails_Init

txt_ownerid.Text = ""
'txt_totapplied.Text = ""
'txt_payor.Text = ""
txt_totpay.Text = ""
txt_totcol.Text = ""
'txt_rebate.Text = ""
'txt_penalty.Text = ""

txt_remarks.Text = ""
txt_totunpaid.Text = ""

End Sub

Private Sub Clear_WOOwner()

'fg_Owner.Clear
'Call Owner_Init

fg_Unpaid.Clear
Call Unpaid_Init

fg_Applied.Clear
Call Applied_Init

fg_Payment.Clear
Call Payment_Init

fg_PDetails.Clear
Call PDetails_Init

'txt_totapplied.Text = ""
txt_totpay.Text = ""
'txt_rebate.Text = ""
'txt_penalty.Text = ""

txt_totunpaid.Text = ""
txt_totcol.Text = ""
'txt_remarks.Text = ""

End Sub

Private Sub Unpaid_Init()

fg_Unpaid.Cols = 9
fg_Unpaid.Rows = 2

fg_Unpaid.ColWidth(0) = 200
fg_Unpaid.ColWidth(1) = 1000
fg_Unpaid.ColWidth(2) = 1500
fg_Unpaid.ColWidth(3) = 2000
fg_Unpaid.ColWidth(4) = 1500
fg_Unpaid.ColWidth(5) = 1500
fg_Unpaid.ColWidth(6) = 1500
fg_Unpaid.ColWidth(7) = 2500
fg_Unpaid.ColWidth(8) = 3000

fg_Unpaid.TextMatrix(0, 1) = "Year"
fg_Unpaid.TextMatrix(0, 2) = "TD"
fg_Unpaid.TextMatrix(0, 3) = "PIN"
fg_Unpaid.TextMatrix(0, 4) = "Amount"
fg_Unpaid.TextMatrix(0, 5) = "Category"
fg_Unpaid.TextMatrix(0, 6) = "A-Value"
fg_Unpaid.TextMatrix(0, 7) = "Block : Lot"
fg_Unpaid.TextMatrix(0, 8) = "Barangay"

End Sub

Private Sub Unpaid_Update()

fg_Unpaid.ColWidth(0) = 200
fg_Unpaid.ColWidth(1) = 1000
fg_Unpaid.ColWidth(2) = 1500
fg_Unpaid.ColWidth(3) = 2000
fg_Unpaid.ColWidth(4) = 1500
fg_Unpaid.ColWidth(5) = 1500
fg_Unpaid.ColWidth(6) = 1500
fg_Unpaid.ColWidth(7) = 2500
fg_Unpaid.ColWidth(8) = 3000

fg_Unpaid.TextMatrix(0, 1) = "Year"
fg_Unpaid.TextMatrix(0, 2) = "TD"
fg_Unpaid.TextMatrix(0, 3) = "PIN"
fg_Unpaid.TextMatrix(0, 4) = "Amount"
fg_Unpaid.TextMatrix(0, 5) = "Category"
fg_Unpaid.TextMatrix(0, 6) = "A-Value"
fg_Unpaid.TextMatrix(0, 7) = "Block : Lot"
fg_Unpaid.TextMatrix(0, 8) = "Barangay"

End Sub

Private Sub Applied_Init()

fg_Applied.Cols = 11
fg_Applied.Rows = 2

fg_Applied.ColWidth(0) = 200
fg_Applied.ColWidth(1) = 1000
fg_Applied.ColWidth(2) = 1500
fg_Applied.ColWidth(3) = 2000
fg_Applied.ColWidth(4) = 1500
fg_Applied.ColWidth(5) = 1500
fg_Applied.ColWidth(6) = 1500
fg_Applied.ColWidth(7) = 1500
fg_Applied.ColWidth(8) = 1500
fg_Applied.ColWidth(9) = 2500
fg_Applied.ColWidth(10) = 3000

fg_Applied.TextMatrix(0, 1) = "Year"
fg_Applied.TextMatrix(0, 2) = "TD"
fg_Applied.TextMatrix(0, 3) = "PIN"
fg_Applied.TextMatrix(0, 4) = "Amount"
fg_Applied.TextMatrix(0, 5) = "Category"
fg_Applied.TextMatrix(0, 6) = "A-Value"
fg_Applied.TextMatrix(0, 7) = "Penalty"
fg_Applied.TextMatrix(0, 8) = "Rebate"
fg_Applied.TextMatrix(0, 9) = "Block : Lot"
fg_Applied.TextMatrix(0, 10) = "Barangay"

End Sub

Private Sub Owner_Init()

fg_Owner.Cols = 4
fg_Owner.Rows = 2

fg_Owner.ColWidth(0) = 200
fg_Owner.ColWidth(1) = 2500
fg_Owner.ColWidth(2) = 2500
fg_Owner.ColWidth(3) = 1000

fg_Owner.TextMatrix(0, 1) = "Name"
fg_Owner.TextMatrix(0, 2) = "Address"
fg_Owner.TextMatrix(0, 3) = "ID"

End Sub

Private Sub Owner_Update()

fg_Owner.ColWidth(0) = 200
fg_Owner.ColWidth(1) = 2500
fg_Owner.ColWidth(2) = 2500
fg_Owner.ColWidth(3) = 1000

fg_Owner.TextMatrix(0, 1) = "Name"
fg_Owner.TextMatrix(0, 2) = "Address"
fg_Owner.TextMatrix(0, 3) = "ID"

End Sub

Private Sub Payment_Init()

fg_Payment.Cols = 4
fg_Payment.Rows = 2

fg_Payment.ColWidth(0) = 200
fg_Payment.ColWidth(1) = 1000
fg_Payment.ColWidth(2) = 3500
fg_Payment.ColWidth(3) = 1500

fg_Payment.TextMatrix(0, 1) = "Type"
fg_Payment.TextMatrix(0, 2) = "Details"
fg_Payment.TextMatrix(0, 3) = "Amount"

End Sub

Private Sub PDetails_Init()

fg_PDetails.Cols = 16
fg_PDetails.Rows = 2

fg_PDetails.ColWidth(0) = 200
fg_PDetails.ColWidth(1) = 1000
fg_PDetails.ColWidth(2) = 1000
fg_PDetails.ColWidth(3) = 2500
fg_PDetails.ColWidth(4) = 1000
fg_PDetails.ColWidth(5) = 1500
fg_PDetails.ColWidth(6) = 2000
fg_PDetails.ColWidth(7) = 1500
fg_PDetails.ColWidth(8) = 1500
fg_PDetails.ColWidth(9) = 1500
fg_PDetails.ColWidth(10) = 1500
fg_PDetails.ColWidth(11) = 1500
fg_PDetails.ColWidth(12) = 3000
fg_PDetails.ColWidth(13) = 2500
fg_PDetails.ColWidth(14) = 2000
fg_PDetails.ColWidth(15) = 3500

fg_PDetails.TextMatrix(0, 1) = "Date"
fg_PDetails.TextMatrix(0, 2) = "O.R. No."
fg_PDetails.TextMatrix(0, 3) = "Owner"
fg_PDetails.TextMatrix(0, 4) = "Year"
fg_PDetails.TextMatrix(0, 5) = "TD"
fg_PDetails.TextMatrix(0, 6) = "PIN"
fg_PDetails.TextMatrix(0, 7) = "Amount"
fg_PDetails.TextMatrix(0, 8) = "Category"
fg_PDetails.TextMatrix(0, 9) = "A-Value"
fg_PDetails.TextMatrix(0, 10) = "Penalty"
fg_PDetails.TextMatrix(0, 11) = "Rebate"
fg_PDetails.TextMatrix(0, 12) = "Received from"
fg_PDetails.TextMatrix(0, 13) = "Block : Lot"
fg_PDetails.TextMatrix(0, 14) = "Barangay"
fg_PDetails.TextMatrix(0, 15) = "Remarks"

End Sub

Private Sub PDetails_Update()

fg_PDetails.ColWidth(0) = 200
fg_PDetails.ColWidth(1) = 1000
fg_PDetails.ColWidth(2) = 1000
fg_PDetails.ColWidth(3) = 2500
fg_PDetails.ColWidth(4) = 1000
fg_PDetails.ColWidth(5) = 1500
fg_PDetails.ColWidth(6) = 2000
fg_PDetails.ColWidth(7) = 1500
fg_PDetails.ColWidth(8) = 1500
fg_PDetails.ColWidth(9) = 1500
fg_PDetails.ColWidth(10) = 1500
fg_PDetails.ColWidth(11) = 1500
fg_PDetails.ColWidth(12) = 3000
fg_PDetails.ColWidth(13) = 2500
fg_PDetails.ColWidth(14) = 2000
fg_PDetails.ColWidth(15) = 3500

fg_PDetails.TextMatrix(0, 1) = "Date"
fg_PDetails.TextMatrix(0, 2) = "O.R. No."
fg_PDetails.TextMatrix(0, 3) = "Owner"
fg_PDetails.TextMatrix(0, 4) = "Year"
fg_PDetails.TextMatrix(0, 5) = "TD"
fg_PDetails.TextMatrix(0, 6) = "PIN"
fg_PDetails.TextMatrix(0, 7) = "Amount"
fg_PDetails.TextMatrix(0, 8) = "Category"
fg_PDetails.TextMatrix(0, 9) = "A-Value"
fg_PDetails.TextMatrix(0, 10) = "Penalty"
fg_PDetails.TextMatrix(0, 11) = "Rebate"
fg_PDetails.TextMatrix(0, 12) = "Received from"
fg_PDetails.TextMatrix(0, 13) = "Block : Lot"
fg_PDetails.TextMatrix(0, 14) = "Barangay"
fg_PDetails.TextMatrix(0, 15) = "Remarks"

End Sub

Private Sub txt_or_Change()

txt_td.Text = ""
txt_pin.Text = ""
txt_owner.Text = ""
Call Clear_All

End Sub

Private Sub txt_or_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_owner_Change()
    txt_td.Text = ""
    txt_pin.Text = ""
    Call Clear_All
End Sub

Private Sub txt_owner_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call cmd_findowner_Click
End Sub

Private Sub txt_payor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_PIN_Change()
    txt_td.Text = ""
    txt_owner.Text = ""
    Call Clear_All
End Sub

Private Sub txt_PIN_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call cmd_findpin_Click
End Sub

Private Sub txt_remarks_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_td_Change()
    txt_pin.Text = ""
    txt_owner.Text = ""
    Call Clear_All
End Sub

Private Sub txt_td_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call cmd_findtd_Click
End Sub
