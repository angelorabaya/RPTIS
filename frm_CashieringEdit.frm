VERSION 5.00
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_CashieringEdit 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Edit Applied Details"
   ClientHeight    =   1995
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4695
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1995
   ScaleWidth      =   4695
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_calcrebate 
      Height          =   330
      Left            =   4095
      TabIndex        =   13
      Top             =   960
      Width           =   405
   End
   Begin VB.CommandButton cmd_calcpenalty 
      Height          =   330
      Left            =   4095
      TabIndex        =   12
      Top             =   585
      Width           =   405
   End
   Begin VB.CommandButton cmd_calcamt 
      Height          =   330
      Left            =   4095
      TabIndex        =   11
      Top             =   195
      Width           =   405
   End
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2010
      TabIndex        =   4
      Top             =   1425
      Width           =   1245
   End
   Begin VB.CommandButton cmd_apply 
      Caption         =   "Apply"
      Height          =   375
      Left            =   3255
      TabIndex        =   3
      Top             =   1425
      Width           =   1245
   End
   Begin XtremeSuiteControls.FlatEdit txt_namount 
      Height          =   345
      Left            =   885
      TabIndex        =   0
      Top             =   180
      Width           =   1560
      _Version        =   851970
      _ExtentX        =   2752
      _ExtentY        =   609
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_npenalty 
      Height          =   345
      Left            =   885
      TabIndex        =   1
      Top             =   570
      Width           =   1560
      _Version        =   851970
      _ExtentX        =   2752
      _ExtentY        =   609
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_oamount 
      Height          =   345
      Left            =   2520
      TabIndex        =   7
      Top             =   180
      Width           =   1560
      _Version        =   851970
      _ExtentX        =   2752
      _ExtentY        =   609
      _StockProps     =   77
      ForeColor       =   8454143
      BackColor       =   8388608
      BackColor       =   8388608
      Locked          =   -1  'True
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin XtremeSuiteControls.FlatEdit txt_openalty 
      Height          =   345
      Left            =   2520
      TabIndex        =   8
      Top             =   570
      Width           =   1560
      _Version        =   851970
      _ExtentX        =   2752
      _ExtentY        =   609
      _StockProps     =   77
      ForeColor       =   8454143
      BackColor       =   8388608
      BackColor       =   8388608
      Locked          =   -1  'True
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin XtremeSuiteControls.FlatEdit txt_nrebate 
      Height          =   345
      Left            =   885
      TabIndex        =   2
      Top             =   960
      Width           =   1560
      _Version        =   851970
      _ExtentX        =   2752
      _ExtentY        =   609
      _StockProps     =   77
      BackColor       =   -2147483643
   End
   Begin XtremeSuiteControls.FlatEdit txt_orebate 
      Height          =   345
      Left            =   2520
      TabIndex        =   9
      Top             =   960
      Width           =   1560
      _Version        =   851970
      _ExtentX        =   2752
      _ExtentY        =   609
      _StockProps     =   77
      ForeColor       =   8454143
      BackColor       =   8388608
      BackColor       =   8388608
      Locked          =   -1  'True
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Rebate"
      Height          =   195
      Left            =   135
      TabIndex        =   10
      Top             =   1035
      Width           =   525
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Penalty"
      Height          =   195
      Left            =   135
      TabIndex        =   6
      Top             =   645
      Width           =   525
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Amount"
      Height          =   195
      Left            =   135
      TabIndex        =   5
      Top             =   270
      Width           =   540
   End
End
Attribute VB_Name = "frm_CashieringEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public pPos As Long

Private Sub cmd_apply_Click()

If txt_namount.Text <> "" And Val(txt_namount.Text) < Val(txt_oamount.Text) Then
    frm_Cashiering.fg_Applied.TextMatrix(pPos, 4) = Format(txt_namount.Text, "#########.00")
End If

If txt_npenalty.Text <> "" Then
    frm_Cashiering.fg_Applied.TextMatrix(pPos, 7) = Format(txt_npenalty.Text, "#########.00")
End If

If txt_nrebate.Text <> "" Then
    frm_Cashiering.fg_Applied.TextMatrix(pPos, 8) = Format(txt_nrebate.Text, "#########.00")
End If

Call frm_Cashiering.Get_TotApplied

Unload Me

End Sub

Private Sub cmd_calcamt_Click()
    frm_Calculator.pOwner = 1
    frm_Calculator.Show 0, Me
End Sub

Private Sub cmd_calcpenalty_Click()
    frm_Calculator.pOwner = 2
    frm_Calculator.Show 0, Me
End Sub

Private Sub cmd_calcrebate_Click()
    frm_Calculator.pOwner = 3
    frm_Calculator.Show 0, Me
End Sub

Private Sub cmd_cancel_Click()
    Unload Me
End Sub
