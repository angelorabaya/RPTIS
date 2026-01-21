VERSION 5.00
Begin VB.Form frm_MACHINERYPA 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Property Appraisal"
   ClientHeight    =   5655
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9285
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5655
   ScaleWidth      =   9285
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmb_ause 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   6405
      TabIndex        =   18
      Top             =   3885
      Width           =   2640
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   16
      Left            =   6405
      TabIndex        =   47
      Top             =   1680
      Width           =   2625
   End
   Begin VB.TextBox txt_kind 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   1980
      TabIndex        =   0
      Top             =   105
      Width           =   7035
   End
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   6840
      TabIndex        =   22
      Top             =   5130
      Width           =   1095
   End
   Begin VB.CommandButton cmd_save 
      Caption         =   "Save"
      Height          =   345
      Left            =   7935
      TabIndex        =   21
      Top             =   5130
      Width           =   1095
   End
   Begin VB.ComboBox cmb_condition 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frm_MACHINERYPA.frx":0000
      Left            =   1980
      List            =   "frm_MACHINERYPA.frx":000A
      TabIndex        =   4
      Top             =   1695
      Width           =   2640
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   18
      Left            =   6405
      Locked          =   -1  'True
      TabIndex        =   20
      Top             =   4695
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   17
      Left            =   6405
      TabIndex        =   19
      Top             =   4290
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   15
      Left            =   6405
      TabIndex        =   17
      Top             =   3480
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   14
      Left            =   6405
      TabIndex        =   16
      Top             =   3075
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   13
      Left            =   6405
      TabIndex        =   15
      Top             =   2685
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   12
      Left            =   6405
      TabIndex        =   14
      Top             =   2295
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   11
      Left            =   6405
      TabIndex        =   13
      Top             =   1290
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   10
      Left            =   6405
      TabIndex        =   12
      Top             =   885
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   9
      Left            =   1980
      TabIndex        =   11
      Top             =   4695
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   8
      Left            =   1980
      TabIndex        =   10
      Top             =   4290
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   7
      Left            =   1980
      TabIndex        =   9
      Top             =   3885
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   6
      Left            =   1980
      TabIndex        =   8
      Top             =   3480
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   5
      Left            =   1980
      TabIndex        =   7
      Top             =   3075
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   4
      Left            =   1980
      TabIndex        =   6
      Top             =   2685
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   3
      Left            =   1980
      TabIndex        =   5
      Top             =   2295
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   2
      Left            =   1980
      TabIndex        =   3
      Top             =   1275
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   1
      Left            =   1980
      TabIndex        =   2
      Top             =   885
      Width           =   2625
   End
   Begin VB.TextBox txt_field 
      Appearance      =   0  'Flat
      Height          =   345
      Index           =   0
      Left            =   1980
      TabIndex        =   1
      Top             =   495
      Width           =   7035
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      Caption         =   "Classification"
      Height          =   195
      Left            =   4860
      TabIndex        =   46
      Top             =   1755
      Width           =   915
   End
   Begin VB.Label Label23 
      AutoSize        =   -1  'True
      Caption         =   "Market Value"
      Height          =   195
      Left            =   4860
      TabIndex        =   45
      Top             =   3600
      Width           =   945
   End
   Begin VB.Label Label22 
      AutoSize        =   -1  'True
      Caption         =   "Assessed Value"
      Height          =   195
      Left            =   4860
      TabIndex        =   44
      Top             =   4770
      Width           =   1125
   End
   Begin VB.Label Label21 
      AutoSize        =   -1  'True
      Caption         =   "Assessment Level"
      Height          =   195
      Left            =   4860
      TabIndex        =   43
      Top             =   4380
      Width           =   1275
   End
   Begin VB.Label Label20 
      AutoSize        =   -1  'True
      Caption         =   "Actual Use"
      Height          =   195
      Left            =   4860
      TabIndex        =   42
      Top             =   3990
      Width           =   780
   End
   Begin VB.Label Label19 
      AutoSize        =   -1  'True
      Caption         =   "Depreciated Value"
      Height          =   195
      Left            =   4860
      TabIndex        =   41
      Top             =   3165
      Width           =   1320
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      Caption         =   "Value"
      Height          =   195
      Left            =   5175
      TabIndex        =   40
      Top             =   2760
      Width           =   405
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      Caption         =   "%"
      Height          =   195
      Left            =   5175
      TabIndex        =   39
      Top             =   2385
      Width           =   120
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      Caption         =   "Total Depreciation"
      Height          =   195
      Left            =   4860
      TabIndex        =   38
      Top             =   2115
      Width           =   1305
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      Caption         =   "Rate of Depreciation"
      Height          =   195
      Left            =   4860
      TabIndex        =   37
      Top             =   1365
      Width           =   1470
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      Caption         =   "No. of Years Used"
      Height          =   195
      Left            =   4860
      TabIndex        =   36
      Top             =   960
      Width           =   1305
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      Caption         =   "RCN"
      Height          =   195
      Left            =   240
      TabIndex        =   35
      Top             =   4800
      Width           =   345
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      Caption         =   "Conversion Factor"
      Height          =   195
      Left            =   240
      TabIndex        =   34
      Top             =   4395
      Width           =   1290
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      Caption         =   "Original Cost"
      Height          =   195
      Left            =   240
      TabIndex        =   33
      Top             =   4005
      Width           =   885
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Year of Initial Operation"
      Height          =   195
      Left            =   240
      TabIndex        =   32
      Top             =   3570
      Width           =   1650
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Year Installed"
      Height          =   195
      Left            =   240
      TabIndex        =   31
      Top             =   3180
      Width           =   960
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Remaining"
      Height          =   195
      Left            =   555
      TabIndex        =   30
      Top             =   2775
      Width           =   750
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Estimated"
      Height          =   195
      Left            =   555
      TabIndex        =   29
      Top             =   2385
      Width           =   690
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Economic Life"
      Height          =   195
      Left            =   240
      TabIndex        =   28
      Top             =   2100
      Width           =   1005
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Condition"
      Height          =   195
      Left            =   240
      TabIndex        =   27
      Top             =   1755
      Width           =   660
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Date Acquired"
      Height          =   195
      Left            =   240
      TabIndex        =   26
      Top             =   1350
      Width           =   1020
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Capacity/HP"
      Height          =   195
      Left            =   240
      TabIndex        =   25
      Top             =   975
      Width           =   915
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Brand and Model"
      Height          =   195
      Left            =   240
      TabIndex        =   24
      Top             =   570
      Width           =   1215
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Kind of Machinery"
      Height          =   195
      Left            =   240
      TabIndex        =   23
      Top             =   165
      Width           =   1275
   End
End
Attribute VB_Name = "frm_MACHINERYPA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmb_ause_KeyPress(KeyAscii As Integer)

Dim llngRet As Long
Dim lstrFind As String
Dim objcb As New ComboClass
  
If KeyAscii >= 33 And KeyAscii <= 126 Then
    If cmb_ause.SelLength = 0 Then
       lstrFind = cmb_ause.Text & Chr(KeyAscii)
    Else
       lstrFind = Left$(cmb_ause.Text, cmb_ause.SelStart) & Chr(KeyAscii)
    End If
    llngRet = objcb.WinCBFindString(cmb_ause.hwnd, lstrFind, False)
    If llngRet <> -1 Then
       cmb_ause.ListIndex = llngRet
       cmb_ause.SelStart = Len(lstrFind)
       cmb_ause.SelLength = Len(cmb_ause.Text) - cmb_ause.SelStart
       KeyAscii = 0
    Else
        cmb_ause = ""
        cmb_ause.SelStart = 0
        cmb_ause.SelLength = Len(cmb_ause.Text) - cmb_ause.SelStart
        KeyAscii = 0
    End If
End If

If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub cmb_ause_KeyUp(KeyCode As Integer, Shift As Integer)

Dim lause As String

If KeyCode = 112 Then
    lause = cmb_ause.Text
    frm_Classification.Show 1, Me
    Call Get_Classification
    If lause <> "" Then cmb_ause.Text = lause
End If

End Sub

Private Sub cmb_condition_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub cmd_save_Click()

Dim lrow As Long

If txt_kind.Text <> "" And txt_field(15).Text <> "" And txt_field(18).Text <> "" Then
    If frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 22) = "" Then
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 1) = txt_kind.Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 2) = txt_field(0).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 3) = txt_field(1).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 4) = txt_field(2).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 5) = cmb_condition.Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 6) = txt_field(3).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 7) = txt_field(4).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 8) = txt_field(5).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 9) = txt_field(6).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 10) = txt_field(7).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 11) = txt_field(8).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 12) = txt_field(9).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 13) = txt_field(10).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 14) = txt_field(11).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 15) = txt_field(16).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 16) = txt_field(12).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 17) = txt_field(13).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 18) = txt_field(14).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 19) = txt_field(15).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 20) = cmb_ause.Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 21) = txt_field(17).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(1, 22) = txt_field(18).Text
    Else
        frm_MACHINERY.fg_PAppraisal.AddItem ""
        lrow = frm_MACHINERY.fg_PAppraisal.Rows - 1
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 1) = txt_kind.Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 2) = txt_field(0).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 3) = txt_field(1).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 4) = txt_field(2).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 5) = cmb_condition.Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 6) = txt_field(3).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 7) = txt_field(4).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 8) = txt_field(5).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 9) = txt_field(6).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 10) = txt_field(7).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 11) = txt_field(8).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 12) = txt_field(9).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 13) = txt_field(10).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 14) = txt_field(11).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 15) = txt_field(16).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 16) = txt_field(12).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 17) = txt_field(13).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 18) = txt_field(14).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 19) = txt_field(15).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 20) = cmb_ause.Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 21) = txt_field(17).Text
        frm_MACHINERY.fg_PAppraisal.TextMatrix(lrow, 22) = txt_field(18).Text
    End If
End If

Unload Me
Call frm_MACHINERY.Update_PAssessment

End Sub

Private Sub Form_Load()
    Call Get_Classification
    txt_field(16).Text = "Machinery"
End Sub

Private Sub Get_Classification()

Dim RS_Class As ADODB.Recordset

Set RS_Class = New ADODB.Recordset
RS_Class.Open "SELECT tblclassification.c_desc" & _
    " From tblclassification" & _
    " ORDER BY tblclassification.c_desc", oCon_Svr, adOpenStatic, adLockReadOnly

cmb_ause.Clear
Do While Not RS_Class.EOF

    cmb_ause.AddItem RS_Class("c_desc")
    
    RS_Class.MoveNext
Loop

Set RS_Class = Nothing

End Sub

Private Sub txt_field_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_field_LostFocus(Index As Integer)

If Index = 8 Then
    If txt_field(7).Text <> "" And txt_field(8).Text <> "" Then
        txt_field(9).Text = Nearten((Val(txt_field(7).Text) * Val(txt_field(8).Text)))
    End If
End If

If Index = 12 Then
    If txt_field(9).Text <> "" And txt_field(12).Text <> "" Then
        txt_field(13).Text = Nearten((Val(txt_field(9).Text) * Val(txt_field(12).Text)) / 100)
        'txt_field(17).Text = txt_field(12).Text
        
        If txt_field(9).Text <> "" And txt_field(13).Text <> "" Then
            txt_field(14).Text = (Val(txt_field(9).Text) - Val(txt_field(13).Text))
        End If
    End If
End If

If Index = 14 Then
    If txt_field(14).Text = "" And txt_field(7).Text <> "" Then
        txt_field(15).Text = txt_field(7).Text
    Else
        txt_field(15).Text = txt_field(14).Text
    End If
End If

If Index = 17 Then
    If txt_field(15).Text <> "" And txt_field(17).Text <> "" Then
        txt_field(18).Text = Nearten((Val(txt_field(15).Text) * Val(txt_field(17).Text)) / 100)
    End If
End If

End Sub

Private Sub txt_kind_Change()

If Len(txt_kind.Text) > 200 Then
    txt_kind.Text = Left$(txt_kind.Text, 200)
End If

End Sub

Private Sub txt_kind_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub
