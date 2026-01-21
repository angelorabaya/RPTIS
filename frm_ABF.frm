VERSION 5.00
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_ABF 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ABF Entry"
   ClientHeight    =   2655
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4290
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2655
   ScaleWidth      =   4290
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   345
      Left            =   2760
      TabIndex        =   7
      Top             =   2145
      Width           =   1320
   End
   Begin VB.CommandButton cmd_search 
      Caption         =   "Search"
      Height          =   315
      Left            =   2775
      TabIndex        =   2
      Top             =   135
      Width           =   675
   End
   Begin XtremeSuiteControls.FlatEdit txt_tdno 
      Height          =   315
      Left            =   735
      TabIndex        =   1
      Top             =   135
      Width           =   2025
      _Version        =   851970
      _ExtentX        =   3572
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_amount 
      Height          =   315
      Left            =   735
      TabIndex        =   6
      Top             =   2145
      Width           =   1440
      _Version        =   851970
      _ExtentX        =   2540
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.Label lbl_year 
      Height          =   300
      Left            =   1530
      TabIndex        =   14
      Top             =   1725
      Width           =   2535
      _Version        =   851970
      _ExtentX        =   4471
      _ExtentY        =   529
      _StockProps     =   79
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Year"
      Height          =   195
      Left            =   735
      TabIndex        =   13
      Top             =   1785
      Width           =   330
   End
   Begin XtremeSuiteControls.Label lbl_ownerid 
      Height          =   300
      Left            =   120
      TabIndex        =   12
      Top             =   945
      Visible         =   0   'False
      Width           =   510
      _Version        =   851970
      _ExtentX        =   900
      _ExtentY        =   529
      _StockProps     =   79
   End
   Begin XtremeSuiteControls.Label lbl_categ 
      Height          =   300
      Left            =   1530
      TabIndex        =   11
      Top             =   1275
      Width           =   2535
      _Version        =   851970
      _ExtentX        =   4471
      _ExtentY        =   529
      _StockProps     =   79
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Category"
      Height          =   195
      Left            =   735
      TabIndex        =   10
      Top             =   1350
      Width           =   630
   End
   Begin XtremeSuiteControls.Label lbl_owner 
      Height          =   300
      Left            =   1530
      TabIndex        =   9
      Top             =   900
      Width           =   2535
      _Version        =   851970
      _ExtentX        =   4471
      _ExtentY        =   529
      _StockProps     =   79
   End
   Begin XtremeSuiteControls.Label lbl_pin 
      Height          =   300
      Left            =   1530
      TabIndex        =   8
      Top             =   540
      Width           =   2535
      _Version        =   851970
      _ExtentX        =   4471
      _ExtentY        =   529
      _StockProps     =   79
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Amount"
      Height          =   195
      Left            =   135
      TabIndex        =   5
      Top             =   2205
      Width           =   540
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Owner"
      Height          =   195
      Left            =   735
      TabIndex        =   4
      Top             =   945
      Width           =   465
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "PIN"
      Height          =   195
      Left            =   735
      TabIndex        =   3
      Top             =   585
      Width           =   270
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "TD"
      Height          =   195
      Left            =   135
      TabIndex        =   0
      Top             =   210
      Width           =   225
   End
End
Attribute VB_Name = "frm_ABF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_add_Click()

Dim RS_ABF As ADODB.Recordset

Set RS_ABF = New ADODB.Recordset
RS_ABF.Open "SELECT * FROM tblcharges" & _
    " WHERE (((tblcharges.cg_billyear)='2009') AND ((tblcharges.cg_arp)='" & txt_tdno.Text & "'))", oCon_Svr, adOpenStatic, adLockOptimistic

If RS_ABF.EOF Then
    RS_ABF.AddNew
    RS_ABF("cg_billyear") = "2009"
    RS_ABF("cg_ownerid") = lbl_ownerid.Caption
    RS_ABF("cg_category") = lbl_categ.Caption & " - ABF"
    RS_ABF("cg_pin") = lbl_pin.Caption
    RS_ABF("cg_arp") = txt_tdno.Text
    RS_ABF("cg_amount") = Val(txt_amount.Text)
    RS_ABF("cg_runbal") = 0
    RS_ABF.Update
    
    txt_tdno.SetFocus
Else
    MsgBox "Duplicate Entry!", vbCritical + vbOKOnly
End If

Set RS_ABF = Nothing

End Sub

Private Sub cmd_search_Click()

Dim RS_ABF As ADODB.Recordset

'check if land
Set RS_ABF = New ADODB.Recordset
RS_ABF.Open "SELECT tblland.lnd_arp, tblland.lnd_pin, tblland.lnd_ownerid, tblowner.ownr_name" & _
    " FROM tblland INNER JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblland.lnd_arp)='" & txt_tdno.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_ABF.EOF Then
    lbl_pin.Caption = RS_ABF("lnd_pin")
    lbl_owner.Caption = RS_ABF("ownr_name")
    lbl_categ.Caption = "Land"
    lbl_ownerid.Caption = RS_ABF("lnd_ownerid")
End If

Set RS_ABF = Nothing

'check if building
Set RS_ABF = New ADODB.Recordset
RS_ABF.Open "SELECT tblbuilding.b_arp, tblbuilding.b_pin, tblbuilding.b_ownerid, tblowner.ownr_name" & _
    " FROM tblbuilding INNER JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblbuilding.b_arp)='" & txt_tdno.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_ABF.EOF Then
    lbl_pin.Caption = RS_ABF("b_pin")
    lbl_owner.Caption = RS_ABF("ownr_name")
    lbl_categ.Caption = "Building"
    lbl_ownerid.Caption = RS_ABF("b_ownerid")
End If

Set RS_ABF = Nothing

'check if machinery
Set RS_ABF = New ADODB.Recordset
RS_ABF.Open "SELECT tblmachinery.m_arp, tblmachinery.m_pin, tblowner.ownr_ctrlno, tblowner.ownr_name" & _
    " FROM tblmachinery INNER JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
    " WHERE (((tblmachinery.m_arp)='" & txt_tdno.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_ABF.EOF Then
    lbl_pin.Caption = RS_ABF("m_pin")
    lbl_owner.Caption = RS_ABF("m_owner")
    lbl_categ.Caption = "Machinery"
    lbl_ownerid.Caption = RS_ABF("ownr_ctrlno")
End If

Set RS_ABF = Nothing

End Sub

Private Sub Form_Load()
    lbl_year.Caption = "2009"
End Sub

Private Sub txt_tdno_Change()

lbl_pin.Caption = ""
lbl_owner.Caption = ""
lbl_categ.Caption = ""
txt_amount.Text = ""

End Sub
