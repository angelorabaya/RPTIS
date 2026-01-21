VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_Users 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Users Module"
   ClientHeight    =   6015
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4860
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6015
   ScaleWidth      =   4860
   StartUpPosition =   2  'CenterScreen
   Begin XtremeSuiteControls.CheckBox chk_admin 
      Height          =   300
      Left            =   165
      TabIndex        =   11
      Top             =   1755
      Width           =   1365
      _Version        =   851970
      _ExtentX        =   2408
      _ExtentY        =   529
      _StockProps     =   79
      Caption         =   "Administration"
      UseVisualStyle  =   -1  'True
   End
   Begin VB.CommandButton cmd_delete 
      Caption         =   "Delete"
      Height          =   225
      Left            =   3765
      TabIndex        =   7
      Top             =   5655
      Width           =   945
   End
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   1215
      Left            =   3240
      TabIndex        =   3
      Top             =   1695
      Width           =   1455
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_Users 
      Height          =   2460
      Left            =   180
      TabIndex        =   9
      Top             =   3195
      Width           =   4515
      _ExtentX        =   7964
      _ExtentY        =   4339
      _Version        =   393216
      BackColorBkg    =   14737632
      FocusRect       =   2
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XtremeSuiteControls.CheckBox chk_assessor 
      Height          =   300
      Left            =   165
      TabIndex        =   12
      Top             =   2130
      Width           =   1740
      _Version        =   851970
      _ExtentX        =   3069
      _ExtentY        =   529
      _StockProps     =   79
      Caption         =   "Assessor's Modules"
      UseVisualStyle  =   -1  'True
   End
   Begin XtremeSuiteControls.CheckBox chk_treasury 
      Height          =   300
      Left            =   165
      TabIndex        =   13
      Top             =   2565
      Width           =   2010
      _Version        =   851970
      _ExtentX        =   3545
      _ExtentY        =   529
      _StockProps     =   79
      Caption         =   "Treasury Modules"
      UseVisualStyle  =   -1  'True
   End
   Begin VB.Label Label4 
      BackColor       =   &H00800000&
      Caption         =   "Access Rights"
      ForeColor       =   &H0080FFFF&
      Height          =   270
      Left            =   180
      TabIndex        =   10
      Top             =   1395
      Width           =   4515
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Confirm"
      Height          =   195
      Left            =   180
      TabIndex        =   8
      Top             =   945
      Width           =   525
   End
   Begin MSForms.TextBox txt_confirm 
      Height          =   315
      Left            =   1110
      TabIndex        =   2
      Top             =   915
      Width           =   1890
      VariousPropertyBits=   751847451
      Size            =   "3334;556"
      PasswordChar    =   42
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label3 
      BackColor       =   &H00800000&
      Caption         =   "User's List"
      ForeColor       =   &H0000FFFF&
      Height          =   210
      Left            =   180
      TabIndex        =   6
      Top             =   2985
      Width           =   4515
   End
   Begin MSForms.TextBox txt_password 
      Height          =   315
      Left            =   1110
      TabIndex        =   1
      Top             =   555
      Width           =   1890
      VariousPropertyBits=   751847451
      Size            =   "3334;556"
      PasswordChar    =   42
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Password"
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   585
      Width           =   690
   End
   Begin MSForms.TextBox txt_username 
      Height          =   315
      Left            =   1110
      TabIndex        =   0
      Top             =   195
      Width           =   1890
      VariousPropertyBits=   751847451
      Size            =   "3334;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "User Name"
      Height          =   195
      Left            =   180
      TabIndex        =   4
      Top             =   240
      Width           =   795
   End
End
Attribute VB_Name = "frm_Users"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_add_Click()

Dim RS_Users As ADODB.Recordset
Dim lpass, lresult As String

If txt_password.Text = txt_confirm.Text Then

Set RS_Users = New ADODB.Recordset
RS_Users.Open "select * from tblusers", oCon_Svr, adOpenStatic, adLockOptimistic

lresult = "F"
Do While Not RS_Users.EOF

    lpass = crypt("D", "PROVINCIAL_ASSESSORS", RTrim$(RS_Users("u_password")))
    If UCase(RS_Users("u_username")) = UCase(txt_username.Text) And UCase(lpass) = UCase(txt_password.Text) Then
        lresult = "T"
        Exit Do
    End If

    RS_Users.MoveNext
Loop

If lresult = "F" And txt_username.Text <> "" And txt_password.Text <> "" Then
    RS_Users.AddNew
    RS_Users("u_username") = txt_username.Text
    RS_Users("u_password") = crypt("E", "PROVINCIAL_ASSESSORS", RTrim$(txt_password.Text))
    
    If chk_admin.Value = xtpChecked Then RS_Users("u_admin") = "Y"
    If chk_assessor.Value = xtpChecked Then RS_Users("u_assessor") = "Y"
    If chk_treasury.Value = xtpChecked Then RS_Users("u_treasury") = "Y"
    
    RS_Users.Update
End If

Set RS_Users = Nothing

Call Get_Users

txt_username.Text = ""
txt_password.Text = ""
txt_confirm.Text = ""
txt_username.SetFocus

Else
    MsgBox "Passwords does not match", vbCritical, "Warning!"
    txt_password.SetFocus
End If

End Sub

Private Sub cmd_delete_Click()

Dim RS_Users As ADODB.Recordset

Set RS_Users = New ADODB.Recordset
RS_Users.Open "DELETE FROM tblusers" & _
    " WHERE (((tblusers.u_username)='" & fg_Users.TextMatrix(fg_Users.Row, 1) & " ') AND ((tblusers.u_password)='" & fg_Users.TextMatrix(fg_Users.Row, 2) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic

Set RS_Users = Nothing

Call Get_Users

'MsgBox fg_Users.TextMatrix(fg_Users.Row, 1)

End Sub

Private Sub Form_Load()

Call Get_Users

End Sub

Private Sub Get_Users()

Dim RS_Users As ADODB.Recordset

Set RS_Users = New ADODB.Recordset
RS_Users.Open "SELECT tblusers.u_username, tblusers.u_password, tblusers.u_admin,tblusers.u_assessor,tblusers.u_treasury" & _
    " From tblusers" & _
    " WHERE (((tblusers.u_username)<>'admin'))" & _
    " ORDER BY tblusers.u_username", oCon_Svr, adOpenStatic, adLockReadOnly

Set fg_Users.DataSource = RS_Users

Set RS_Users = Nothing

fg_Users.ColWidth(0) = 200
fg_Users.ColWidth(1) = 1500
fg_Users.ColWidth(2) = 1500
fg_Users.ColWidth(3) = 800
fg_Users.ColWidth(4) = 800
fg_Users.ColWidth(5) = 800

fg_Users.TextMatrix(0, 1) = "User Name"
fg_Users.TextMatrix(0, 2) = "Password"
fg_Users.TextMatrix(0, 3) = "Admin"
fg_Users.TextMatrix(0, 4) = "Assessor"
fg_Users.TextMatrix(0, 5) = "Tresury"

End Sub
