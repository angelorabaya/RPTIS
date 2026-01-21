VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frm_BUILDPAppraisal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Property Appraisal"
   ClientHeight    =   4665
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4590
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4665
   ScaleWidth      =   4590
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_save 
      Caption         =   "Save"
      Height          =   345
      Left            =   3450
      TabIndex        =   10
      Top             =   4125
      Width           =   900
   End
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   2505
      TabIndex        =   11
      Top             =   4125
      Width           =   900
   End
   Begin MSForms.TextBox cmb_bucc 
      Height          =   330
      Left            =   2340
      TabIndex        =   2
      Top             =   930
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Description"
      Height          =   195
      Left            =   210
      TabIndex        =   21
      Top             =   240
      Width           =   795
   End
   Begin MSForms.TextBox txt_desc 
      Height          =   330
      Left            =   2340
      TabIndex        =   0
      Top             =   150
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Assessed Value"
      Height          =   195
      Left            =   210
      TabIndex        =   20
      Top             =   3765
      Width           =   1125
   End
   Begin MSForms.TextBox txt_avalue 
      Height          =   330
      Left            =   2340
      TabIndex        =   9
      Top             =   3690
      Width           =   2025
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Assessment Level"
      Height          =   195
      Left            =   210
      TabIndex        =   19
      Top             =   3390
      Width           =   1275
   End
   Begin MSForms.TextBox txt_alevel 
      Height          =   330
      Left            =   2340
      TabIndex        =   8
      Top             =   3300
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Rate of Completion"
      Height          =   195
      Left            =   210
      TabIndex        =   18
      Top             =   1365
      Width           =   1350
   End
   Begin MSForms.TextBox txt_rcompletion 
      Height          =   330
      Left            =   2340
      TabIndex        =   3
      Top             =   1320
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_dmvalue 
      Height          =   330
      Left            =   2340
      TabIndex        =   7
      Top             =   2895
      Width           =   2025
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_dcost 
      Height          =   330
      Left            =   2340
      TabIndex        =   6
      Top             =   2505
      Width           =   2025
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_drate 
      Height          =   330
      Left            =   2340
      TabIndex        =   5
      Top             =   2115
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_mvalue 
      Height          =   330
      Left            =   2340
      TabIndex        =   4
      Top             =   1710
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_farea 
      Height          =   330
      Left            =   2340
      TabIndex        =   1
      Top             =   540
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Depreciated Market Value"
      Height          =   195
      Left            =   210
      TabIndex        =   17
      Top             =   2970
      Width           =   1860
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Depreciation Cost"
      Height          =   195
      Left            =   210
      TabIndex        =   16
      Top             =   2580
      Width           =   1260
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Depreciation Rate"
      Height          =   195
      Left            =   210
      TabIndex        =   15
      Top             =   2175
      Width           =   1290
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Market Value"
      Height          =   195
      Left            =   210
      TabIndex        =   14
      Top             =   1785
      Width           =   945
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Base Unit Construction Cost"
      Height          =   195
      Left            =   210
      TabIndex        =   13
      Top             =   975
      Width           =   1980
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Floor Area"
      Height          =   195
      Left            =   210
      TabIndex        =   12
      Top             =   615
      Width           =   720
   End
End
Attribute VB_Name = "frm_BUILDPAppraisal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub cmd_save_Click()

Call txt_alevel_LostFocus
Call txt_drate_LostFocus
Call txt_rcompletion_LostFocus

If txt_farea.Text <> "" And cmb_bucc.Text <> "" And txt_mvalue.Text <> "" And txt_drate.Text <> "" And txt_dcost.Text <> "" And txt_dmvalue.Text <> "" Then
    If frm_BUILDING.fg_PAppraisal.TextMatrix(1, 1) = "" Then
        frm_BUILDING.fg_PAppraisal.TextMatrix(1, 1) = txt_desc.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix(1, 2) = txt_farea.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix(1, 3) = cmb_bucc.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix(1, 4) = txt_rcompletion.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix(1, 5) = txt_mvalue.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix(1, 6) = txt_drate.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix(1, 7) = txt_dcost.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix(1, 8) = txt_dmvalue.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix(1, 9) = txt_alevel.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix(1, 10) = txt_avalue.Text
    Else
        frm_BUILDING.fg_PAppraisal.AddItem ""
        frm_BUILDING.fg_PAppraisal.TextMatrix((frm_BUILDING.fg_PAppraisal.Rows - 1), 1) = txt_desc.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix((frm_BUILDING.fg_PAppraisal.Rows - 1), 2) = txt_farea.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix((frm_BUILDING.fg_PAppraisal.Rows - 1), 3) = cmb_bucc.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix((frm_BUILDING.fg_PAppraisal.Rows - 1), 4) = txt_rcompletion.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix((frm_BUILDING.fg_PAppraisal.Rows - 1), 5) = txt_mvalue.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix((frm_BUILDING.fg_PAppraisal.Rows - 1), 6) = txt_drate.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix((frm_BUILDING.fg_PAppraisal.Rows - 1), 7) = txt_dcost.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix((frm_BUILDING.fg_PAppraisal.Rows - 1), 8) = txt_dmvalue.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix((frm_BUILDING.fg_PAppraisal.Rows - 1), 9) = txt_alevel.Text
        frm_BUILDING.fg_PAppraisal.TextMatrix((frm_BUILDING.fg_PAppraisal.Rows - 1), 10) = txt_avalue.Text
    End If
End If

Call frm_BUILDING.Get_PAssessment
Unload Me

End Sub

Private Sub Form_Load()

'Dim i As Long

txt_farea.Text = frm_BUILDING.txt_totfarea.Text
txt_rcompletion.Text = 100

'for bucc
'For i = 0 To UBound(frm_BUILDING.pBUCC)
'    cmb_bucc.AddItem frm_BUILDING.pBUCC(i)
'Next

End Sub

Private Sub txt_alevel_LostFocus()

txt_avalue.Text = Nearten(Val(txt_dmvalue.Text) * (Val(txt_alevel.Text) / 100))

End Sub

Private Sub txt_desc_Change()
    txt_desc.Text = StrConv(txt_desc.Text, vbProperCase)
End Sub

Private Sub txt_drate_GotFocus()
    txt_drate.Text = "0"
End Sub

Private Sub txt_drate_LostFocus()

txt_dcost.Text = Nearten(Val(txt_mvalue.Text) * (Val(txt_drate.Text) / 100))
txt_dmvalue.Text = Val(txt_mvalue.Text) - Val(txt_dcost.Text)

End Sub

Private Sub txt_rcompletion_LostFocus()

txt_mvalue.Text = Nearten((IIf(Val(txt_farea.Text) = 0, 1, Val(txt_farea.Text)) * Val(cmb_bucc.Text)) * (Val(txt_rcompletion.Text) / 100))

End Sub
