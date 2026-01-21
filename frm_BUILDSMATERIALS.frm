VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frm_BUILDSMATERIALS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Structural Materials"
   ClientHeight    =   1800
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4200
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1800
   ScaleWidth      =   4200
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_save 
      Caption         =   "Save"
      Height          =   315
      Left            =   3135
      TabIndex        =   3
      Top             =   1320
      Width           =   930
   End
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   315
      Left            =   2205
      TabIndex        =   4
      Top             =   1320
      Width           =   930
   End
   Begin VB.ComboBox cmb_mused 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1425
      TabIndex        =   2
      Top             =   870
      Width           =   2640
   End
   Begin VB.ComboBox cmb_spart 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1425
      TabIndex        =   1
      Top             =   480
      Width           =   2640
   End
   Begin MSForms.TextBox txt_floor 
      Height          =   330
      Left            =   1425
      TabIndex        =   0
      Top             =   105
      Width           =   600
      VariousPropertyBits=   746604571
      Size            =   "1058;582"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Materials Used"
      Height          =   195
      Left            =   195
      TabIndex        =   7
      Top             =   930
      Width           =   1050
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Structural Part"
      Height          =   195
      Left            =   195
      TabIndex        =   6
      Top             =   540
      Width           =   1005
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Floor"
      Height          =   195
      Left            =   195
      TabIndex        =   5
      Top             =   165
      Width           =   345
   End
End
Attribute VB_Name = "frm_BUILDSMATERIALS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmb_mused_KeyPress(KeyAscii As Integer)

Dim llngRet As Long
Dim lstrFind As String
Dim objcb As New ComboClass
  
If KeyAscii >= 33 And KeyAscii <= 126 Then
    If cmb_mused.SelLength = 0 Then
       lstrFind = cmb_mused.Text & Chr(KeyAscii)
    Else
       lstrFind = Left$(cmb_mused.Text, cmb_mused.SelStart) & Chr(KeyAscii)
    End If
    llngRet = objcb.WinCBFindString(cmb_mused.hwnd, lstrFind, False)
    If llngRet <> -1 Then
       cmb_mused.ListIndex = llngRet
       cmb_mused.SelStart = Len(lstrFind)
       cmb_mused.SelLength = Len(cmb_mused.Text) - cmb_mused.SelStart
       KeyAscii = 0
    Else
        cmb_mused = ""
        cmb_mused.SelStart = 0
        cmb_mused.SelLength = Len(cmb_mused.Text) - cmb_mused.SelStart
        KeyAscii = 0
    End If
End If

If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub cmb_mused_KeyUp(KeyCode As Integer, Shift As Integer)

If KeyCode = 112 Then
    frm_mused.Show 1, Me
    Call Populate_Used
    cmb_mused.SetFocus
End If

End Sub

Private Sub cmb_spart_KeyPress(KeyAscii As Integer)

Dim llngRet As Long
Dim lstrFind As String
Dim objcb As New ComboClass
  
If KeyAscii >= 33 And KeyAscii <= 126 Then
    If cmb_spart.SelLength = 0 Then
       lstrFind = cmb_spart.Text & Chr(KeyAscii)
    Else
       lstrFind = Left$(cmb_spart.Text, cmb_spart.SelStart) & Chr(KeyAscii)
    End If
    llngRet = objcb.WinCBFindString(cmb_spart.hwnd, lstrFind, False)
    If llngRet <> -1 Then
       cmb_spart.ListIndex = llngRet
       cmb_spart.SelStart = Len(lstrFind)
       cmb_spart.SelLength = Len(cmb_spart.Text) - cmb_spart.SelStart
       KeyAscii = 0
    Else
        cmb_spart = ""
        cmb_spart.SelStart = 0
        cmb_spart.SelLength = Len(cmb_spart.Text) - cmb_spart.SelStart
        KeyAscii = 0
    End If
End If

If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub cmb_spart_KeyUp(KeyCode As Integer, Shift As Integer)

If KeyCode = 112 Then
    frm_sparts.Show 1, Me
    Call Populate_Spart
    cmb_spart.SetFocus
End If

End Sub

Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub cmd_save_Click()

Dim i As Long
Dim lflag As String

lflag = "F"

If txt_floor.Text <> "" And cmb_spart.Text <> "" And cmb_mused.Text <> "" Then
    If Val(txt_floor.Text) <= Val(frm_BUILDING.txt_nstorey.Text) Then
        If frm_BUILDING.fg_SMaterials.TextMatrix(1, 1) = "" Then
            frm_BUILDING.fg_SMaterials.TextMatrix(1, 1) = txt_floor.Text
            frm_BUILDING.fg_SMaterials.TextMatrix(1, 2) = cmb_spart.Text
            frm_BUILDING.fg_SMaterials.TextMatrix(1, 3) = cmb_mused.Text
        Else
            'For i = 1 To (frm_BUILDING.fg_SMaterials.Rows - 1)
            '    If frm_BUILDING.fg_SMaterials.TextMatrix(i, 1) = txt_floor.Text And frm_BUILDING.fg_SMaterials.TextMatrix(i, 2) = cmb_spart.Text Then
            '        lflag = "T"
            '        Exit For
            '    End If
            'Next
            
            'If lflag = "F" Then
                frm_BUILDING.fg_SMaterials.AddItem ""
                frm_BUILDING.fg_SMaterials.TextMatrix((frm_BUILDING.fg_SMaterials.Rows - 1), 1) = txt_floor.Text
                frm_BUILDING.fg_SMaterials.TextMatrix((frm_BUILDING.fg_SMaterials.Rows - 1), 2) = cmb_spart.Text
                frm_BUILDING.fg_SMaterials.TextMatrix((frm_BUILDING.fg_SMaterials.Rows - 1), 3) = cmb_mused.Text
            'End If
        End If
    End If
End If

cmb_spart.Text = ""
cmb_mused.Text = ""
cmb_spart.SetFocus

End Sub

Private Sub Form_Load()

Call Populate_Spart
Call Populate_Used

End Sub

Private Sub Populate_Spart()

Dim RS_SPart As ADODB.Recordset

Set RS_SPart = New ADODB.Recordset
RS_SPart.Open "SELECT tblsmaterials.mtrl_desc" & _
    " From tblsmaterials" & _
    " ORDER BY tblsmaterials.mtrl_desc", oCon_Svr, adOpenStatic, adLockReadOnly

cmb_spart.Clear
Do While Not RS_SPart.EOF

    cmb_spart.AddItem RS_SPart("mtrl_desc")

    RS_SPart.MoveNext
Loop

Set RS_SPart = Nothing

End Sub

Private Sub Populate_Used()

Dim RS_MUsed As ADODB.Recordset

Set RS_MUsed = New ADODB.Recordset
RS_MUsed.Open "SELECT tblumaterials.um_desc" & _
    " From tblumaterials" & _
    " ORDER BY tblumaterials.um_desc", oCon_Svr, adOpenStatic, adLockReadOnly

cmb_mused.Clear
Do While Not RS_MUsed.EOF

    cmb_mused.AddItem RS_MUsed("um_desc")

    RS_MUsed.MoveNext
Loop

Set RS_MUsed = Nothing

End Sub
