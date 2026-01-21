VERSION 5.00
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_Paytype 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Payment Type"
   ClientHeight    =   3045
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   4275
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3045
   ScaleWidth      =   4275
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_banklkp 
      Height          =   330
      Left            =   3765
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   585
      Width           =   330
   End
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   360
      Left            =   1665
      TabIndex        =   12
      Top             =   2505
      Width           =   1215
   End
   Begin VB.CommandButton cmd_ok 
      Caption         =   "OK"
      Height          =   360
      Left            =   2865
      TabIndex        =   11
      Top             =   2505
      Width           =   1215
   End
   Begin XtremeSuiteControls.FlatEdit txt_checkno 
      Height          =   330
      Left            =   1020
      TabIndex        =   5
      Top             =   960
      Width           =   3060
      _Version        =   851970
      _ExtentX        =   5397
      _ExtentY        =   582
      _StockProps     =   77
      BackColor       =   -2147483643
      Enabled         =   0   'False
   End
   Begin XtremeSuiteControls.ComboBox cmb_bank 
      Height          =   315
      Left            =   1020
      TabIndex        =   2
      Top             =   600
      Width           =   2715
      _Version        =   851970
      _ExtentX        =   4789
      _ExtentY        =   556
      _StockProps     =   77
      BackColor       =   -2147483643
      Enabled         =   0   'False
   End
   Begin XtremeSuiteControls.RadioButton rb_cash 
      Height          =   300
      Left            =   195
      TabIndex        =   0
      Top             =   195
      Width           =   825
      _Version        =   851970
      _ExtentX        =   1455
      _ExtentY        =   529
      _StockProps     =   79
      Caption         =   "Cash"
      UseVisualStyle  =   -1  'True
   End
   Begin XtremeSuiteControls.RadioButton rb_check 
      Height          =   300
      Left            =   1080
      TabIndex        =   1
      Top             =   210
      Width           =   870
      _Version        =   851970
      _ExtentX        =   1535
      _ExtentY        =   529
      _StockProps     =   79
      Caption         =   "Check"
      UseVisualStyle  =   -1  'True
   End
   Begin XtremeSuiteControls.DateTimePicker txt_date 
      Height          =   345
      Left            =   1020
      TabIndex        =   6
      Top             =   1335
      Width           =   3060
      _Version        =   851970
      _ExtentX        =   5397
      _ExtentY        =   609
      _StockProps     =   68
      Enabled         =   0   'False
      Format          =   1
   End
   Begin XtremeSuiteControls.FlatEdit txt_amount 
      Height          =   330
      Left            =   1020
      TabIndex        =   9
      Top             =   1725
      Width           =   3060
      _Version        =   851970
      _ExtentX        =   5397
      _ExtentY        =   582
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_remarks 
      Height          =   330
      Left            =   1020
      TabIndex        =   10
      Top             =   2100
      Width           =   3060
      _Version        =   851970
      _ExtentX        =   5397
      _ExtentY        =   582
      _StockProps     =   77
      BackColor       =   -2147483643
      Enabled         =   0   'False
   End
   Begin XtremeSuiteControls.RadioButton rb_other 
      Height          =   300
      Left            =   2040
      TabIndex        =   14
      Top             =   210
      Width           =   870
      _Version        =   851970
      _ExtentX        =   1535
      _ExtentY        =   529
      _StockProps     =   79
      Caption         =   "Other"
      UseVisualStyle  =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label5 
      Height          =   195
      Left            =   195
      TabIndex        =   13
      Top             =   2175
      Width           =   630
      _Version        =   851970
      _ExtentX        =   1111
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Remarks"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label4 
      Height          =   195
      Left            =   195
      TabIndex        =   8
      Top             =   1800
      Width           =   540
      _Version        =   851970
      _ExtentX        =   953
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Amount"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label3 
      Height          =   195
      Left            =   195
      TabIndex        =   7
      Top             =   1395
      Width           =   345
      _Version        =   851970
      _ExtentX        =   609
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Date"
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label2 
      Height          =   195
      Left            =   195
      TabIndex        =   4
      Top             =   1020
      Width           =   765
      _Version        =   851970
      _ExtentX        =   1349
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Check No."
      AutoSize        =   -1  'True
   End
   Begin XtremeSuiteControls.Label Label1 
      Height          =   195
      Left            =   195
      TabIndex        =   3
      Top             =   660
      Width           =   375
      _Version        =   851970
      _ExtentX        =   661
      _ExtentY        =   344
      _StockProps     =   79
      Caption         =   "Bank"
      AutoSize        =   -1  'True
   End
End
Attribute VB_Name = "frm_Paytype"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub cmd_ok_Click()

If rb_cash.Value = True Then
    If frm_Cashiering.fg_Payment.TextMatrix(1, 1) = "" Then
        frm_Cashiering.fg_Payment.TextMatrix(1, 1) = "Cash"
        frm_Cashiering.fg_Payment.TextMatrix(1, 3) = Format(txt_amount.Text, "#########.00")
    Else
        frm_Cashiering.fg_Payment.AddItem ""
        frm_Cashiering.fg_Payment.TextMatrix(frm_Cashiering.fg_Payment.Rows - 1, 1) = "Cash"
        frm_Cashiering.fg_Payment.TextMatrix(frm_Cashiering.fg_Payment.Rows - 1, 3) = Format(txt_amount.Text, "#########.00")
    End If
End If

If rb_check.Value = True Then
    If frm_Cashiering.fg_Payment.TextMatrix(1, 1) = "" Then
        frm_Cashiering.fg_Payment.TextMatrix(1, 1) = "Check"
        frm_Cashiering.fg_Payment.TextMatrix(1, 2) = cmb_bank.Text & "-" & txt_checkno.Text & "-" & Format(txt_date.Value, "mm/dd/yyyy")
        frm_Cashiering.fg_Payment.TextMatrix(1, 3) = Format(txt_amount.Text, "#########.00")
    Else
        frm_Cashiering.fg_Payment.AddItem ""
        frm_Cashiering.fg_Payment.TextMatrix(frm_Cashiering.fg_Payment.Rows - 1, 1) = "Check"
        frm_Cashiering.fg_Payment.TextMatrix(frm_Cashiering.fg_Payment.Rows - 1, 2) = cmb_bank.Text & "-" & txt_checkno.Text & "-" & Format(txt_date.Value, "mm/dd/yyyy")
        frm_Cashiering.fg_Payment.TextMatrix(frm_Cashiering.fg_Payment.Rows - 1, 3) = Format(txt_amount.Text, "#########.00")
    End If
End If

If rb_other.Value = True Then
    If frm_Cashiering.fg_Payment.TextMatrix(1, 1) = "" Then
        frm_Cashiering.fg_Payment.TextMatrix(1, 1) = "Other"
        frm_Cashiering.fg_Payment.TextMatrix(1, 2) = txt_remarks.Text
        frm_Cashiering.fg_Payment.TextMatrix(1, 3) = Format(txt_amount.Text, "#########.00")
    Else
        frm_Cashiering.fg_Payment.AddItem ""
        frm_Cashiering.fg_Payment.TextMatrix(frm_Cashiering.fg_Payment.Rows - 1, 1) = "Other"
        frm_Cashiering.fg_Payment.TextMatrix(frm_Cashiering.fg_Payment.Rows - 1, 2) = txt_remarks.Text
        frm_Cashiering.fg_Payment.TextMatrix(frm_Cashiering.fg_Payment.Rows - 1, 3) = Format(txt_amount.Text, "#########.00")
    End If
End If


Call frm_Cashiering.Get_TotPay
Unload Me

End Sub

Private Sub Form_Load()

Dim RS_Bank As ADODB.Recordset

rb_cash.Value = True
txt_date.Value = Now()
    
Set RS_Bank = New ADODB.Recordset
RS_Bank.Open "SELECT BankLst.bnk_name" & _
    " From BankLst" & _
    " ORDER BY BankLst.bnk_name", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Bank.EOF

    cmb_bank.AddItem RS_Bank("bnk_name")

    RS_Bank.MoveNext
Loop

Set RS_Bank = Nothing
    
    'cmb_bank.AddItem "China Bank"
    'cmb_bank.AddItem "Metro Bank"
    'cmb_bank.AddItem "Land Bank"
End Sub

Private Sub rb_cash_Click()

If rb_cash.Value = True Then
    cmb_bank.Enabled = False
    txt_checkno.Enabled = False
    txt_date.Enabled = False
    txt_remarks.Enabled = False
    'txt_amount.SetFocus
End If

End Sub

Private Sub rb_check_Click()

If rb_check.Value = True Then
    cmb_bank.Enabled = True
    txt_checkno.Enabled = True
    txt_date.Enabled = True
    txt_remarks.Enabled = False
    'cmb_bank.SetFocus
End If

End Sub

Private Sub rb_other_Click()

If rb_other.Value = True Then
    cmb_bank.Enabled = False
    txt_checkno.Enabled = False
    txt_date.Enabled = False
    txt_remarks.Enabled = True
End If

End Sub
