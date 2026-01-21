VERSION 5.00
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_CashieringAddChg 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Add Charge Module"
   ClientHeight    =   4320
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4845
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4320
   ScaleWidth      =   4845
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_calcamt 
      Height          =   330
      Left            =   4260
      TabIndex        =   22
      Top             =   2265
      Width           =   405
   End
   Begin VB.ComboBox cmb_pin 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1395
      TabIndex        =   2
      Top             =   840
      Width           =   3270
   End
   Begin VB.ComboBox cmb_category 
      Height          =   315
      ItemData        =   "frm_addcharge.frx":0000
      Left            =   1395
      List            =   "frm_addcharge.frx":000D
      TabIndex        =   5
      Top             =   1920
      Width           =   3255
   End
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   2205
      TabIndex        =   11
      Top             =   3765
      Width           =   1215
   End
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   345
      Left            =   3420
      TabIndex        =   10
      Top             =   3765
      Width           =   1215
   End
   Begin XtremeSuiteControls.FlatEdit txt_bys 
      Height          =   315
      Left            =   1395
      TabIndex        =   0
      Top             =   120
      Width           =   1425
      _Version        =   851970
      _ExtentX        =   2514
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_bye 
      Height          =   315
      Left            =   1395
      TabIndex        =   1
      Top             =   480
      Width           =   1425
      _Version        =   851970
      _ExtentX        =   2514
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_arp 
      Height          =   315
      Left            =   1395
      TabIndex        =   3
      Top             =   1200
      Width           =   3255
      _Version        =   851970
      _ExtentX        =   5741
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_owner 
      Height          =   315
      Left            =   1395
      TabIndex        =   4
      Top             =   1560
      Width           =   3255
      _Version        =   851970
      _ExtentX        =   5741
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
      Locked          =   -1  'True
   End
   Begin XtremeSuiteControls.FlatEdit txt_amount 
      Height          =   315
      Left            =   1395
      TabIndex        =   6
      Top             =   2280
      Width           =   2865
      _Version        =   851970
      _ExtentX        =   5054
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_avalue 
      Height          =   315
      Left            =   1395
      TabIndex        =   7
      Top             =   2640
      Width           =   3255
      _Version        =   851970
      _ExtentX        =   5741
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_blot 
      Height          =   315
      Left            =   1395
      TabIndex        =   8
      Top             =   3000
      Width           =   3255
      _Version        =   851970
      _ExtentX        =   5741
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_location 
      Height          =   315
      Left            =   1395
      TabIndex        =   9
      Top             =   3360
      Width           =   3255
      _Version        =   851970
      _ExtentX        =   5741
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.Label Label10 
      Height          =   195
      Left            =   165
      TabIndex        =   21
      Top             =   3435
      Width           =   615
      _Version        =   851970
      _ExtentX        =   1085
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Location"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label9 
      Height          =   195
      Left            =   165
      TabIndex        =   20
      Top             =   3045
      Width           =   795
      _Version        =   851970
      _ExtentX        =   1402
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Block / Lot"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label8 
      Height          =   195
      Left            =   165
      TabIndex        =   19
      Top             =   2685
      Width           =   1125
      _Version        =   851970
      _ExtentX        =   1984
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Assessed Value"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label7 
      Height          =   195
      Left            =   165
      TabIndex        =   18
      Top             =   2340
      Width           =   540
      _Version        =   851970
      _ExtentX        =   953
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Amount"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label6 
      Height          =   195
      Left            =   165
      TabIndex        =   17
      Top             =   1965
      Width           =   630
      _Version        =   851970
      _ExtentX        =   1111
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Category"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label5 
      Height          =   195
      Left            =   165
      TabIndex        =   16
      Top             =   1590
      Width           =   465
      _Version        =   851970
      _ExtentX        =   820
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Owner"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label4 
      Height          =   195
      Left            =   165
      TabIndex        =   15
      Top             =   1230
      Width           =   225
      _Version        =   851970
      _ExtentX        =   397
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "TD"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label3 
      Height          =   195
      Left            =   165
      TabIndex        =   14
      Top             =   885
      Width           =   270
      _Version        =   851970
      _ExtentX        =   476
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "PIN"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label2 
      Height          =   195
      Left            =   165
      TabIndex        =   13
      Top             =   525
      Width           =   990
      _Version        =   851970
      _ExtentX        =   1746
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Bill Year (End)"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label1 
      Height          =   195
      Left            =   165
      TabIndex        =   12
      Top             =   180
      Width           =   1035
      _Version        =   851970
      _ExtentX        =   1826
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Bill Year (Start)"
      AutoSize        =   -1  'True
   End
End
Attribute VB_Name = "frm_CashieringAddChg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmb_category_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmd_add_Click()

Dim RS_Charge As ADODB.Recordset
Dim RS_ChargeChk As ADODB.Recordset
Dim i As Long

Set RS_Charge = New ADODB.Recordset
RS_Charge.Open "SELECT * FROM tblcharges" & _
    " WHERE (((tblcharges.cg_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

If txt_bys.Text <> "" And txt_bye.Text <> "" And cmb_pin.Text <> "" And txt_arp.Text <> "" And cmb_category.Text <> "" And txt_amount.Text <> "" And txt_avalue.Text <> "" Then
    If Val(txt_bys.Text) < 2010 And Val(txt_bye.Text) < 2010 Then
        If txt_bys.Text <> txt_bye.Text Then
            For i = Val(txt_bys.Text) To Val(txt_bye.Text)
                'check if existing
                Set RS_ChargeChk = New ADODB.Recordset
                RS_ChargeChk.Open "SELECT tblcharges.cg_billyear, tblcharges.cg_arp" & _
                    " From tblcharges" & _
                    " WHERE (((tblcharges.cg_billyear)='" & i & "') AND ((tblcharges.cg_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
            
                If RS_ChargeChk.EOF Then
                    RS_Charge.AddNew
                    RS_Charge("cg_billyear") = i
                    RS_Charge("cg_ownerid") = frm_Cashiering.txt_ownerid.Text
                    RS_Charge("cg_category") = cmb_category.Text
                    RS_Charge("cg_pin") = cmb_pin.Text
                    RS_Charge("cg_arp") = txt_arp.Text
                    RS_Charge("cg_avalue") = Val(txt_avalue.Text)
                    RS_Charge("cg_amount") = Val(txt_amount.Text)
                    RS_Charge("cg_runbal") = 0
                    RS_Charge("cg_blklot") = txt_blot.Text
                    RS_Charge("cg_location") = txt_location.Text
                    RS_Charge.Update
                End If
                
                Set RS_ChargeChk = Nothing
            Next
        Else
            'check if existing
            Set RS_ChargeChk = New ADODB.Recordset
            RS_ChargeChk.Open "SELECT tblcharges.cg_billyear, tblcharges.cg_arp" & _
                " From tblcharges" & _
                " WHERE (((tblcharges.cg_billyear)='" & txt_bys.Text & "') AND ((tblcharges.cg_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
            
            If RS_ChargeChk.EOF Then
                RS_Charge.AddNew
                RS_Charge("cg_billyear") = Val(txt_bys.Text)
                RS_Charge("cg_ownerid") = frm_Cashiering.txt_ownerid.Text
                RS_Charge("cg_category") = cmb_category.Text
                RS_Charge("cg_pin") = cmb_pin.Text
                RS_Charge("cg_arp") = txt_arp.Text
                RS_Charge("cg_avalue") = Val(txt_avalue.Text)
                RS_Charge("cg_amount") = Val(txt_amount.Text)
                RS_Charge("cg_runbal") = 0
                RS_Charge("cg_blklot") = txt_blot.Text
                RS_Charge("cg_location") = txt_location.Text
                RS_Charge.Update
            End If
        End If
        
        Unload Me
    Else
        MsgBox "Invalid Entries!", vbCritical + vbOKOnly, "Warning!"
    End If
Else
    MsgBox "Invalid Entries!", vbCritical + vbOKOnly, "Warning!"
End If

Set RS_ChargeChk = Nothing
Set RS_Charge = Nothing

Call frm_Cashiering.cmd_getcharges_Click

End Sub

Private Sub cmd_calcamt_Click()
    frm_Calculator.pOwner = 5
    frm_Calculator.Show 0, Me
End Sub

Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Call Get_Property
    txt_owner.Text = frm_Cashiering.fg_Owner.TextMatrix(frm_Cashiering.fg_Owner.Row, 1)
End Sub

Private Sub Get_Property()

Dim RS_Land As ADODB.Recordset
Dim RS_Building As ADODB.Recordset
Dim RS_Machinery As ADODB.Recordset

'process land
Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_pin" & _
    " From tblland" & _
    " WHERE (((tblland.lnd_ownerid)=" & frm_Cashiering.txt_ownerid.Text & ") AND ((tblland.lnd_status)='A') AND ((tblland.lnd_tax)<>0))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Land.EOF
    cmb_pin.AddItem RS_Land("lnd_pin")
    
    RS_Land.MoveNext
Loop

'process building
Set RS_Building = New ADODB.Recordset
RS_Building.Open "SELECT tblbuilding.b_pin" & _
    " From tblbuilding" & _
    " WHERE (((tblbuilding.b_ownerid)=" & frm_Cashiering.txt_ownerid.Text & ") AND ((tblbuilding.b_status)='A') AND ((tblbuilding.b_tax)<>0))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Building.EOF
    cmb_pin.AddItem RS_Building("b_pin")
    
    RS_Building.MoveNext
Loop

'process machinery
Set RS_Machinery = New ADODB.Recordset
RS_Machinery.Open "SELECT tblmachinery.m_pin" & _
    " From tblmachinery" & _
    " WHERE (((tblmachinery.m_owner)='" & frm_Cashiering.fg_Owner.TextMatrix(frm_Cashiering.fg_Owner.Row, 1) & "') AND ((tblmachinery.m_status)='A') AND ((tblmachinery.m_tax)<>0))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Machinery.EOF
    cmb_pin.AddItem RS_Machinery("m_pin")
        
    RS_Machinery.MoveNext
Loop

Set RS_Land = Nothing
Set RS_Building = Nothing
Set RS_Machinery = Nothing

End Sub

Private Sub txt_amount_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_amount_LostFocus()
    txt_avalue.Text = Round(Val(txt_amount.Text) * 50, 2)
End Sub

Private Sub txt_arp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_avalue_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_blot_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_bye_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_bys_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_location_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_owner_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmb_pin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub
