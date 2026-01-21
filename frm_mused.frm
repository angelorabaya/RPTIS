VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_mused 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Materials Used"
   ClientHeight    =   2925
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4410
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2925
   ScaleWidth      =   4410
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_ok 
      Caption         =   "Add"
      Height          =   300
      Left            =   3300
      TabIndex        =   1
      Top             =   465
      Width           =   960
   End
   Begin VB.CommandButton cmd_delete 
      Caption         =   "Delete"
      Height          =   240
      Left            =   3285
      TabIndex        =   2
      Top             =   2580
      Width           =   975
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid dg_mused 
      Height          =   1770
      Left            =   150
      TabIndex        =   4
      Top             =   810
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
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Description"
      Height          =   195
      Left            =   135
      TabIndex        =   3
      Top             =   195
      Width           =   795
   End
   Begin MSForms.TextBox txt_desc 
      Height          =   315
      Left            =   1050
      TabIndex        =   0
      Top             =   135
      Width           =   3225
      VariousPropertyBits=   751847451
      Size            =   "5689;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
End
Attribute VB_Name = "frm_mused"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_delete_Click()

Dim ans As Long
Dim RS_MUsed As ADODB.Recordset

ans = MsgBox("Are you sure you want to delete selected record?", vbYesNo + vbCritical, "Warning!")

If ans = 6 Then
    Set RS_MUsed = New ADODB.Recordset
    RS_MUsed.Open "DELETE FROM tblumaterials" & _
        " WHERE (((tblumaterials.um_ctrlno)=" & dg_mused.TextMatrix(dg_mused.Row, 1) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_MUsed = Nothing

Call Get_MUsed

End Sub

Private Sub cmd_ok_Click()

Dim RS_MU As ADODB.Recordset

On Error Resume Next

Set RS_MU = New ADODB.Recordset
RS_MU.Open "SELECT tblumaterials.um_ctrlno, tblumaterials.um_desc" & _
    " From tblumaterials" & _
    " WHERE (((tblumaterials.um_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

RS_MU.AddNew
RS_MU("um_desc") = txt_desc.Text
RS_MU.Update

Set RS_MU = Nothing

Call Get_MUsed

txt_desc.Text = ""
txt_desc.SetFocus

End Sub

Private Sub Form_Load()

Call Get_MUsed

End Sub

Private Sub Get_MUsed()

Dim RS_MUsed As ADODB.Recordset

Set RS_MUsed = New ADODB.Recordset
RS_MUsed.Open "SELECT tblumaterials.um_ctrlno, tblumaterials.um_desc" & _
    " From tblumaterials" & _
    " ORDER BY tblumaterials.um_desc", oCon_Svr, adOpenStatic, adLockReadOnly

Set dg_mused.DataSource = RS_MUsed

Set RS_MUsed = Nothing

dg_mused.ColWidth(0) = 200
dg_mused.ColWidth(1) = 500
dg_mused.ColWidth(2) = 3000

dg_mused.TextMatrix(0, 1) = "ID"
dg_mused.TextMatrix(0, 2) = "Description"

End Sub

Private Sub txt_desc_Change()
    txt_desc.Text = StrConv(txt_desc.Text, vbProperCase)
End Sub
