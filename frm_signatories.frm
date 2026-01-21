VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_signatories 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Signatories"
   ClientHeight    =   4395
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6450
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4395
   ScaleWidth      =   6450
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_delete 
      Caption         =   "Delete"
      Height          =   240
      Left            =   5280
      TabIndex        =   5
      Top             =   3255
      Width           =   975
   End
   Begin VB.CommandButton cmd_ok 
      Caption         =   "Add"
      Height          =   330
      Left            =   5295
      TabIndex        =   4
      Top             =   1200
      Width           =   960
   End
   Begin VB.ComboBox cmb_code 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frm_signatories.frx":0000
      Left            =   825
      List            =   "frm_signatories.frx":000D
      TabIndex        =   3
      Top             =   1215
      Width           =   1095
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid dg_signatories 
      Height          =   1575
      Left            =   210
      TabIndex        =   11
      Top             =   1680
      Width           =   6045
      _ExtentX        =   10663
      _ExtentY        =   2778
      _Version        =   393216
      AllowBigSelection=   0   'False
      FocusRect       =   2
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Title 2"
      Height          =   195
      Left            =   225
      TabIndex        =   13
      Top             =   915
      Width           =   435
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Title 1"
      Height          =   195
      Left            =   225
      TabIndex        =   12
      Top             =   555
      Width           =   435
   End
   Begin MSForms.TextBox txt_t2 
      Height          =   315
      Left            =   825
      TabIndex        =   2
      Top             =   855
      Width           =   5430
      VariousPropertyBits=   751847451
      Size            =   "9578;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_t1 
      Height          =   315
      Left            =   825
      TabIndex        =   1
      Top             =   495
      Width           =   5430
      VariousPropertyBits=   751847451
      Size            =   "9578;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackColor       =   &H00800000&
      Caption         =   "PCMA - Provincial/City/Municipal Assessor"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   180
      Left            =   345
      TabIndex        =   10
      Top             =   4050
      Width           =   2700
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00800000&
      Caption         =   "RA - Recommending Approval"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   180
      Left            =   345
      TabIndex        =   9
      Top             =   3870
      Width           =   1905
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00800000&
      Caption         =   "AA - Appraised/Assessed"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   180
      Left            =   345
      TabIndex        =   8
      Top             =   3675
      Width           =   1590
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00800000&
      BackStyle       =   1  'Opaque
      Height          =   690
      Left            =   210
      Top             =   3555
      Width           =   6045
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Code"
      Height          =   195
      Left            =   225
      TabIndex        =   7
      Top             =   1260
      Width           =   375
   End
   Begin MSForms.TextBox txt_name 
      Height          =   315
      Left            =   825
      TabIndex        =   0
      Top             =   150
      Width           =   5430
      VariousPropertyBits=   751847451
      Size            =   "9578;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Name"
      Height          =   195
      Left            =   225
      TabIndex        =   6
      Top             =   195
      Width           =   420
   End
End
Attribute VB_Name = "frm_signatories"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmb_code_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmd_delete_Click()

'MsgBox dg_signatories.TextMatrix(dg_signatories.Row, 1)

Dim ans As Long
Dim RS_Sig As ADODB.Recordset

ans = MsgBox("Delete selected record?", vbCritical + vbYesNo, "Warning!")

If ans = 6 Then
    Set RS_Sig = New ADODB.Recordset
    RS_Sig.Open "DELETE FROM tblsignatories" & _
        " WHERE (((tblsignatories.sig_ctrlno)=" & dg_signatories.TextMatrix(dg_signatories.Row, 1) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_Sig = Nothing

Call Get_Signatory
Call Clear_Fields

End Sub

Private Sub cmd_ok_Click()

Dim RS_Sig As ADODB.Recordset

On Error Resume Next

If cmd_ok.Caption = "Add" Then
    Set RS_Sig = New ADODB.Recordset
    RS_Sig.Open "SELECT * From tblsignatories WHERE (((tblsignatories.sig_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

    RS_Sig.AddNew
Else
    Set RS_Sig = New ADODB.Recordset
    RS_Sig.Open "SELECT * FROM tblsignatories" & _
        " WHERE (((tblsignatories.sig_ctrlno)=" & dg_signatories.TextMatrix(dg_signatories.Row, 1) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

RS_Sig("sig_name") = txt_name.Text
RS_Sig("sig_code") = cmb_code.Text
RS_Sig("sig_da") = txt_t1.Text
RS_Sig("sig_db") = txt_t2.Text
RS_Sig.Update

Set RS_Sig = Nothing

Call Get_Signatory
Call Clear_Fields

End Sub

Private Sub Clear_Fields()

txt_name.Text = ""
txt_t1.Text = ""
txt_t2.Text = ""
cmb_code.Text = ""

cmd_ok.Caption = "Add"

txt_name.SetFocus

End Sub

Private Sub cmd_ok_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)

If Button = 2 Then
    Call Clear_Fields
End If

End Sub

Private Sub dg_signatories_Click()

If dg_signatories.TextMatrix(dg_signatories.Row, 1) <> "" Then
    txt_name.Text = dg_signatories.TextMatrix(dg_signatories.Row, 2)
    txt_t1.Text = dg_signatories.TextMatrix(dg_signatories.Row, 4)
    txt_t2.Text = dg_signatories.TextMatrix(dg_signatories.Row, 5)
    cmb_code.Text = dg_signatories.TextMatrix(dg_signatories.Row, 3)
    
    cmd_ok.Caption = "Update"
    txt_name.SetFocus
End If

End Sub

Private Sub Form_Load()

Call Get_Signatory

End Sub

Private Sub Get_Signatory()

Dim RS_Signatory As ADODB.Recordset

'dg_signatories.Clear
'dg_signatories.Rows = 2
'dg_signatories.Cols = 6

Set RS_Signatory = New ADODB.Recordset
RS_Signatory.Open "SELECT tblsignatories.sig_ctrlno, tblsignatories.sig_name, tblsignatories.sig_code, tblsignatories.sig_da, tblsignatories.sig_db" & _
    " From tblsignatories" & _
    " ORDER BY tblsignatories.sig_name, tblsignatories.sig_code", oCon_Svr, adOpenStatic, adLockReadOnly

'Do While Not RS_Signatory.EOF

'    If dg_signatories.TextMatrix(1, 1) = "" Then
'        dg_signatories.TextMatrix(1, 1) = RS_Signatory("sig_ctrlno")
'        dg_signatories.TextMatrix(1, 2) = RS_Signatory("sig_name")
'        dg_signatories.TextMatrix(1, 3) = RS_Signatory("sig_code")
'        dg_signatories.TextMatrix(1, 4) = IIf(IsNull(RS_Signatory("sig_da")), "", RS_Signatory("sig_da"))
'        dg_signatories.TextMatrix(1, 5) = IIf(IsNull(RS_Signatory("sig_db")), "", RS_Signatory("sig_db"))
'    Else
'        dg_signatories.AddItem ""
'        dg_signatories.TextMatrix(dg_signatories.Rows - 1, 1) = RS_Signatory("sig_ctrlno")
'        dg_signatories.TextMatrix(dg_signatories.Rows - 1, 2) = RS_Signatory("sig_name")
'        dg_signatories.TextMatrix(dg_signatories.Rows - 1, 3) = RS_Signatory("sig_code")
'        dg_signatories.TextMatrix(dg_signatories.Rows - 1, 4) = IIf(IsNull(RS_Signatory("sig_da")), "", RS_Signatory("sig_da"))
'        dg_signatories.TextMatrix(dg_signatories.Rows - 1, 5) = IIf(IsNull(RS_Signatory("sig_db")), "", RS_Signatory("sig_db"))
'    End If

'    RS_Signatory.MoveNext
'Loop

Set dg_signatories.DataSource = RS_Signatory

Set RS_Signatory = Nothing

dg_signatories.ColWidth(0) = 200
dg_signatories.ColWidth(1) = 500
dg_signatories.ColWidth(2) = 2000
dg_signatories.ColWidth(3) = 1000
dg_signatories.ColWidth(4) = 2000
dg_signatories.ColWidth(5) = 2000

dg_signatories.TextMatrix(0, 1) = "ID"
dg_signatories.TextMatrix(0, 2) = "Name"
dg_signatories.TextMatrix(0, 3) = "Code"
dg_signatories.TextMatrix(0, 4) = "Title 1"
dg_signatories.TextMatrix(0, 5) = "Title 2"

End Sub

Private Sub txt_name_Change()
    'txt_name.Text = StrConv(txt_name.Text, vbProperCase)
End Sub
