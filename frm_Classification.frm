VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_Classification 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Classification"
   ClientHeight    =   3840
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5550
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3840
   ScaleWidth      =   5550
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmb_measure 
      Height          =   315
      ItemData        =   "frm_Classification.frx":0000
      Left            =   1920
      List            =   "frm_Classification.frx":000A
      TabIndex        =   2
      Top             =   825
      Width           =   2415
   End
   Begin VB.ComboBox cmb_corner 
      Height          =   315
      ItemData        =   "frm_Classification.frx":0025
      Left            =   1920
      List            =   "frm_Classification.frx":002F
      TabIndex        =   1
      Top             =   480
      Width           =   2415
   End
   Begin VB.CommandButton cmd_delete 
      Caption         =   "Delete"
      Height          =   240
      Left            =   4410
      TabIndex        =   5
      Top             =   3465
      Width           =   975
   End
   Begin VB.CommandButton cmd_ok 
      Caption         =   "Add"
      Height          =   630
      Left            =   4440
      TabIndex        =   3
      Top             =   510
      Width           =   960
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid dg_class 
      Height          =   2205
      Left            =   150
      TabIndex        =   4
      Top             =   1260
      Width           =   5235
      _ExtentX        =   9234
      _ExtentY        =   3889
      _Version        =   393216
      AllowBigSelection=   0   'False
      FocusRect       =   2
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Type of Measurement"
      Height          =   195
      Left            =   180
      TabIndex        =   8
      Top             =   885
      Width           =   1545
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Has Corner Influence ?"
      Height          =   195
      Left            =   180
      TabIndex        =   7
      Top             =   540
      Width           =   1635
   End
   Begin MSForms.TextBox txt_desc 
      Height          =   315
      Left            =   1920
      TabIndex        =   0
      Top             =   120
      Width           =   3495
      VariousPropertyBits=   751847451
      Size            =   "6165;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Description"
      Height          =   195
      Left            =   180
      TabIndex        =   6
      Top             =   165
      Width           =   795
   End
End
Attribute VB_Name = "frm_Classification"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmb_corner_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmb_measure_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmd_delete_Click()

Dim RS_Del As ADODB.Recordset
Dim lans As Long

lans = MsgBox("Delete selected record?", vbCritical + vbYesNo, "Warning!")

If lans = 6 Then
    If dg_class.TextMatrix(dg_class.Row, 1) <> "" Then
        Set RS_Del = New ADODB.Recordset
        RS_Del.Open "DELETE FROM tblclassification" & _
            " WHERE (((tblclassification.c_ctrlno)=" & dg_class.TextMatrix(dg_class.Row, 1) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    End If
End If

Set RS_Del = Nothing

Call Get_Class
txt_desc.Text = ""
cmb_corner.Text = ""
cmb_measure.Text = ""
txt_desc.SetFocus

End Sub

Private Sub cmd_ok_Click()

Dim RS_Class As ADODB.Recordset

'On Error Resume Next

If txt_desc.Text <> "" And txt_desc.Text <> "" And cmb_measure.Text <> "" Then
    Set RS_Class = New ADODB.Recordset
    RS_Class.Open "SELECT * FROM tblclassification" & _
        " WHERE (((tblclassification.c_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    RS_Class.AddNew
    RS_Class("c_desc") = txt_desc.Text
    RS_Class("c_cinfluence") = IIf(cmb_corner.Text = "Yes", "Y", "N")
    RS_Class("c_measure") = IIf(cmb_measure.Text = "Square Meter", "S", "H")
    RS_Class.Update

End If

Set RS_Class = Nothing

Call Get_Class
txt_desc.Text = ""
cmb_corner.Text = ""
cmb_measure.Text = ""
txt_desc.SetFocus

End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()

Call Get_Class

End Sub

Private Sub Get_Class()

Dim RS_Class As ADODB.Recordset

Set RS_Class = New ADODB.Recordset
RS_Class.Open "SELECT tblclassification.c_ctrlno, tblclassification.c_desc, tblclassification.c_cinfluence, tblclassification.c_measure" & _
    " From tblclassification" & _
    " ORDER BY tblclassification.c_desc", oCon_Svr, adOpenStatic, adLockReadOnly

Set dg_class.DataSource = RS_Class

Set RS_Class = Nothing

dg_class.ColWidth(0) = 200
dg_class.ColWidth(1) = 500
dg_class.ColWidth(2) = 3000
dg_class.ColWidth(3) = 1500
dg_class.ColWidth(4) = 1500

dg_class.TextMatrix(0, 1) = "ID"
dg_class.TextMatrix(0, 2) = "Description"
dg_class.TextMatrix(0, 3) = "Corner Influence"
dg_class.TextMatrix(0, 4) = "Measurement"

End Sub


