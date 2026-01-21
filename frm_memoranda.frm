VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_memoranda 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Memoranda"
   ClientHeight    =   3330
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6810
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3330
   ScaleWidth      =   6810
   StartUpPosition =   2  'CenterScreen
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid dg_memoranda 
      Height          =   1935
      Left            =   150
      TabIndex        =   0
      Top             =   975
      Width           =   6465
      _ExtentX        =   11404
      _ExtentY        =   3413
      _Version        =   393216
      BackColorBkg    =   14737632
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton cmd_delete 
      Caption         =   "Delete"
      Height          =   240
      Left            =   5640
      TabIndex        =   1
      Top             =   2910
      Width           =   975
   End
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   285
      Left            =   5655
      TabIndex        =   4
      Top             =   660
      Width           =   960
   End
   Begin MSForms.TextBox txt_memoranda 
      Height          =   315
      Left            =   150
      TabIndex        =   3
      Top             =   330
      Width           =   6480
      VariousPropertyBits=   751847451
      Size            =   "11430;556"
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
      TabIndex        =   2
      Top             =   75
      Width           =   795
   End
End
Attribute VB_Name = "frm_memoranda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public pOwner As String

Private Sub cmd_add_Click()

Dim RS_Mrnd As ADODB.Recordset

On Error Resume Next

If cmd_add.Caption = "Add" Then
    Set RS_Mrnd = New ADODB.Recordset
    RS_Mrnd.Open "SELECT * From tblmemoranda WHERE (((tblmemoranda.memo_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

    RS_Mrnd.AddNew
Else
    Set RS_Mrnd = New ADODB.Recordset
    RS_Mrnd.Open "SELECT * From tblmemoranda WHERE (((tblmemoranda.memo_ctrlno)=" & dg_memoranda.TextMatrix(dg_memoranda.Row, 1) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

RS_Mrnd("memo_desc") = txt_memoranda.Text
RS_Mrnd.Update

Set RS_Mrnd = Nothing

Call Get_Memoranda

txt_memoranda.Text = ""
cmd_add.Caption = "Add"
txt_memoranda.SetFocus

End Sub

Private Sub cmd_add_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)

If Button = 2 Then
    txt_memoranda.Text = ""
    cmd_add.Caption = "Add"
End If

End Sub

Private Sub cmd_delete_Click()

Dim RS_Del As ADODB.Recordset
Dim lans As Long

lans = MsgBox("Delete selected record?", vbCritical + vbYesNo, "Warning!")

If lans = 6 Then
    If dg_memoranda.TextMatrix(dg_memoranda.Row, 1) <> "" Then
        Set RS_Del = New ADODB.Recordset
        RS_Del.Open "DELETE FROM tblmemoranda" & _
            " WHERE (((tblmemoranda.memo_ctrlno)=" & dg_memoranda.TextMatrix(dg_memoranda.Row, 1) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    End If
End If

Set RS_Del = Nothing

Call Get_Memoranda
txt_memoranda.Text = ""
cmd_add.Caption = "Add"

End Sub

Private Sub dg_memoranda_Click()

If dg_memoranda.TextMatrix(dg_memoranda.Row, 1) <> "" Then
    txt_memoranda.Text = dg_memoranda.TextMatrix(dg_memoranda.Row, 2)
    cmd_add.Caption = "Update"
End If

End Sub

Private Sub dg_memoranda_DblClick()

If pOwner = "M" Then
    frm_MACHINERY.txt_memo.Text = frm_MACHINERY.txt_memo.Text & dg_memoranda.TextMatrix(dg_memoranda.Row, 2)
End If

If pOwner = "L" Then
    frm_LAND.txt_memo.Text = frm_LAND.txt_memo.Text & dg_memoranda.TextMatrix(dg_memoranda.Row, 2)
End If

If pOwner = "B" Then
    frm_BUILDING.txt_memo.Text = frm_BUILDING.txt_memo.Text & dg_memoranda.TextMatrix(dg_memoranda.Row, 2)
End If

Unload Me

If pOwner = "M" Then frm_MACHINERY.txt_memo.SetFocus
If pOwner = "L" Then frm_LAND.txt_memo.SetFocus
If pOwner = "B" Then frm_BUILDING.txt_memo.SetFocus

End Sub

Private Sub dg_memoranda_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    If pOwner = "M" Then
        frm_MACHINERY.txt_memo.Text = frm_MACHINERY.txt_memo.Text & dg_memoranda.TextMatrix(dg_memoranda.Row, 2)
    End If

    If pOwner = "L" Then
        frm_LAND.txt_memo.Text = frm_LAND.txt_memo.Text & dg_memoranda.TextMatrix(dg_memoranda.Row, 2)
    End If

    If pOwner = "B" Then
        frm_BUILDING.txt_memo.Text = frm_BUILDING.txt_memo.Text & dg_memoranda.TextMatrix(dg_memoranda.Row, 2)
    End If

    Unload Me

    If pOwner = "M" Then frm_MACHINERY.txt_memo.SetFocus
    If pOwner = "L" Then frm_LAND.txt_memo.SetFocus
    If pOwner = "B" Then frm_BUILDING.txt_memo.SetFocus
End If

End Sub

Private Sub Form_Load()

Call Get_Memoranda

End Sub

Private Sub Get_Memoranda()

Dim RS_Memoranda As ADODB.Recordset

'dg_memoranda.Clear
'dg_memoranda.Rows = 2
'dg_memoranda.Cols = 3

Set RS_Memoranda = New ADODB.Recordset
RS_Memoranda.Open "SELECT tblmemoranda.memo_ctrlno, tblmemoranda.memo_desc" & _
    " From tblmemoranda" & _
    " ORDER BY tblmemoranda.memo_ctrlno;", oCon_Svr, adOpenStatic, adLockReadOnly

Set dg_memoranda.DataSource = RS_Memoranda

'Do While Not RS_Memoranda.EOF
    
'    If dg_memoranda.TextMatrix(1, 1) = "" Then
'        dg_memoranda.TextMatrix(1, 1) = RS_Memoranda("memo_ctrlno")
'        dg_memoranda.TextMatrix(1, 2) = RS_Memoranda("memo_desc")
'    Else
'        dg_memoranda.AddItem ""
'        dg_memoranda.TextMatrix(dg_memoranda.Rows - 1, 1) = RS_Memoranda("memo_ctrlno")
'        dg_memoranda.TextMatrix(dg_memoranda.Rows - 1, 2) = RS_Memoranda("memo_desc")
'    End If

'    RS_Memoranda.MoveNext
'Loop

Set RS_Memoranda = Nothing

dg_memoranda.ColWidth(0) = 200
dg_memoranda.ColWidth(1) = 500
dg_memoranda.ColWidth(2) = 5300

dg_memoranda.TextMatrix(0, 1) = "ID"
dg_memoranda.TextMatrix(0, 2) = "Description"

End Sub
