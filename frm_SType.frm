VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_SType 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Structural Type"
   ClientHeight    =   2910
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4425
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2910
   ScaleWidth      =   4425
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_delete 
      Caption         =   "Delete"
      Height          =   240
      Left            =   3315
      TabIndex        =   1
      Top             =   2550
      Width           =   975
   End
   Begin VB.CommandButton cmd_ok 
      Caption         =   "Add"
      Height          =   300
      Left            =   3330
      TabIndex        =   0
      Top             =   435
      Width           =   960
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid dg_stype 
      Height          =   1770
      Left            =   180
      TabIndex        =   2
      Top             =   780
      Width           =   4110
      _ExtentX        =   7250
      _ExtentY        =   3122
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      FocusRect       =   2
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSForms.TextBox txt_desc 
      Height          =   315
      Left            =   1080
      TabIndex        =   4
      Top             =   105
      Width           =   3225
      VariousPropertyBits=   751847451
      Size            =   "5689;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Description"
      Height          =   195
      Left            =   165
      TabIndex        =   3
      Top             =   165
      Width           =   795
   End
End
Attribute VB_Name = "frm_SType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_delete_Click()

Dim ans As Long
Dim RS_SType As ADODB.Recordset

ans = MsgBox("Are you sure you want to delete selected record?", vbYesNo + vbCritical, "Warning!")

If ans = 6 Then
    Set RS_SType = New ADODB.Recordset
    RS_SType.Open "DELETE FROM tblstype" & _
        " WHERE (((tblstype.st_ctrlno)=" & dg_stype.TextMatrix(dg_stype.Row, 1) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_SType = Nothing

Call Get_SType

End Sub

Private Sub cmd_ok_Click()

Dim RS_SM As ADODB.Recordset

On Error Resume Next

Set RS_SM = New ADODB.Recordset
RS_SM.Open "SELECT * FROM tblstype" & _
    " WHERE (((tblstype.st_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

RS_SM.AddNew
RS_SM("st_desc") = txt_desc.Text
RS_SM.Update

Set RS_SM = Nothing

Call Get_SType

txt_desc.Text = ""
txt_desc.SetFocus

End Sub

Private Sub Form_Load()

Call Get_SType

End Sub

Private Sub Get_SType()

Dim RS_SType As ADODB.Recordset

Set RS_SType = New ADODB.Recordset
RS_SType.Open "SELECT tblstype.st_ctrlno, tblstype.st_desc" & _
    " From tblstype" & _
    " ORDER BY tblstype.st_desc", oCon_Svr, adOpenStatic, adLockReadOnly

Set dg_stype.DataSource = RS_SType

Set RS_SType = Nothing

dg_stype.ColWidth(0) = 200
dg_stype.ColWidth(1) = 500
dg_stype.ColWidth(2) = 3000

dg_stype.TextMatrix(0, 1) = "ID"
dg_stype.TextMatrix(0, 2) = "Description"

End Sub

Private Sub txt_desc_Change()
    'txt_desc.Text = StrConv(txt_desc.Text, vbProperCase)
End Sub


