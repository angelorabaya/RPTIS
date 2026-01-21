VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_sparts 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Structural Parts"
   ClientHeight    =   2970
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4410
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2970
   ScaleWidth      =   4410
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_delete 
      Caption         =   "Delete"
      Height          =   240
      Left            =   3285
      TabIndex        =   3
      Top             =   2580
      Width           =   975
   End
   Begin VB.CommandButton cmd_ok 
      Caption         =   "Add"
      Height          =   300
      Left            =   3300
      TabIndex        =   2
      Top             =   465
      Width           =   960
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid dg_sparts 
      Height          =   1770
      Left            =   135
      TabIndex        =   4
      Top             =   810
      Width           =   4125
      _ExtentX        =   7276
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
      Left            =   1050
      TabIndex        =   1
      Top             =   135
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
      Left            =   135
      TabIndex        =   0
      Top             =   195
      Width           =   795
   End
End
Attribute VB_Name = "frm_sparts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_delete_Click()

Dim ans As Long
Dim RS_SParts As ADODB.Recordset

ans = MsgBox("Are you sure you want to delete selected record?", vbYesNo + vbCritical, "Warning!")

If ans = 6 Then
    Set RS_SParts = New ADODB.Recordset
    RS_SParts.Open "DELETE FROM tblsmaterials" & _
        " WHERE (((tblsmaterials.mtrl_ctrlno)=" & dg_sparts.TextMatrix(dg_sparts.Row, 1) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_SParts = Nothing

Call Get_SParts

End Sub

Private Sub cmd_ok_Click()

Dim RS_SM As ADODB.Recordset

On Error Resume Next

Set RS_SM = New ADODB.Recordset
RS_SM.Open "SELECT * From tblsmaterials WHERE (((tblsmaterials.mtrl_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

RS_SM.AddNew
RS_SM("mtrl_desc") = txt_desc.Text
RS_SM.Update

Set RS_SM = Nothing

Call Get_SParts

txt_desc.Text = ""
txt_desc.SetFocus

End Sub

Private Sub Form_Load()

Call Get_SParts

End Sub

Private Sub Get_SParts()

Dim RS_SParts As ADODB.Recordset

Set RS_SParts = New ADODB.Recordset
RS_SParts.Open "SELECT *" & _
    " From tblsmaterials" & _
    " ORDER BY tblsmaterials.mtrl_desc", oCon_Svr, adOpenStatic, adLockReadOnly

Set dg_sparts.DataSource = RS_SParts

Set RS_SParts = Nothing

dg_sparts.ColWidth(0) = 200
dg_sparts.ColWidth(1) = 500
dg_sparts.ColWidth(2) = 3000

dg_sparts.TextMatrix(0, 1) = "ID"
dg_sparts.TextMatrix(0, 2) = "Description"

End Sub

Private Sub txt_desc_Change()
    txt_desc.Text = StrConv(txt_desc.Text, vbProperCase)
End Sub
