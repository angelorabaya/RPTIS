VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frm_BUILDCAItems 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cost of Additional Items"
   ClientHeight    =   5070
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4620
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5070
   ScaleWidth      =   4620
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   2550
      TabIndex        =   12
      Top             =   4560
      Width           =   900
   End
   Begin VB.CommandButton cmd_save 
      Caption         =   "Save"
      Height          =   345
      Left            =   3495
      TabIndex        =   11
      Top             =   4560
      Width           =   900
   End
   Begin MSForms.TextBox txt_buvalue 
      Height          =   330
      Left            =   2385
      TabIndex        =   3
      Top             =   1350
      Width           =   2025
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      Caption         =   "Base Unit Value"
      Height          =   195
      Left            =   255
      TabIndex        =   23
      Top             =   1395
      Width           =   1140
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Base Rate"
      Height          =   195
      Left            =   255
      TabIndex        =   22
      Top             =   1005
      Width           =   750
   End
   Begin MSForms.TextBox txt_brate 
      Height          =   330
      Left            =   2385
      TabIndex        =   2
      Top             =   960
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Floor Area"
      Height          =   195
      Left            =   255
      TabIndex        =   21
      Top             =   1815
      Width           =   720
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Base Unit Construction Cost"
      Height          =   195
      Left            =   255
      TabIndex        =   20
      Top             =   585
      Width           =   1980
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Market Value"
      Height          =   195
      Left            =   255
      TabIndex        =   19
      Top             =   2220
      Width           =   945
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Depreciation Rate"
      Height          =   195
      Left            =   255
      TabIndex        =   18
      Top             =   2610
      Width           =   1290
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Depreciation Cost"
      Height          =   195
      Left            =   255
      TabIndex        =   17
      Top             =   3015
      Width           =   1260
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Depreciated Market Value"
      Height          =   195
      Left            =   255
      TabIndex        =   16
      Top             =   3405
      Width           =   1860
   End
   Begin MSForms.TextBox txt_farea 
      Height          =   330
      Left            =   2385
      TabIndex        =   4
      Top             =   1740
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_bucc 
      Height          =   330
      Left            =   2385
      TabIndex        =   1
      Top             =   570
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
      Left            =   2385
      TabIndex        =   5
      Top             =   2145
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_drate 
      Height          =   330
      Left            =   2385
      TabIndex        =   6
      Top             =   2550
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_dcost 
      Height          =   330
      Left            =   2385
      TabIndex        =   7
      Top             =   2940
      Width           =   2025
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_dmvalue 
      Height          =   330
      Left            =   2385
      TabIndex        =   8
      Top             =   3330
      Width           =   2025
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_desc 
      Height          =   330
      Left            =   2385
      TabIndex        =   0
      Top             =   195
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
      Caption         =   "Description"
      Height          =   195
      Left            =   255
      TabIndex        =   15
      Top             =   240
      Width           =   795
   End
   Begin MSForms.TextBox txt_alevel 
      Height          =   330
      Left            =   2385
      TabIndex        =   9
      Top             =   3735
      Width           =   2025
      VariousPropertyBits=   751847451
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
      Left            =   255
      TabIndex        =   14
      Top             =   3825
      Width           =   1275
   End
   Begin MSForms.TextBox txt_avalue 
      Height          =   330
      Left            =   2385
      TabIndex        =   10
      Top             =   4125
      Width           =   2025
      VariousPropertyBits=   751847455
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
      Left            =   255
      TabIndex        =   13
      Top             =   4200
      Width           =   1125
   End
End
Attribute VB_Name = "frm_BUILDCAItems"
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
Call txt_brate_LostFocus
Call txt_drate_LostFocus
Call txt_farea_LostFocus

If txt_bucc.Text <> "" And txt_brate.Text <> "" And txt_buvalue.Text <> "" And txt_farea.Text <> "" And txt_mvalue.Text <> "" And txt_drate.Text <> "" And txt_dcost.Text <> "" And txt_dmvalue.Text <> "" And txt_alevel.Text <> "" And txt_avalue.Text <> "" Then
    If frm_BUILDING.fg_CAItems.TextMatrix(1, 1) = "" Then
        frm_BUILDING.fg_CAItems.TextMatrix(1, 1) = txt_desc.Text
        frm_BUILDING.fg_CAItems.TextMatrix(1, 2) = txt_bucc.Text
        frm_BUILDING.fg_CAItems.TextMatrix(1, 3) = txt_brate.Text
        frm_BUILDING.fg_CAItems.TextMatrix(1, 4) = txt_buvalue.Text
        frm_BUILDING.fg_CAItems.TextMatrix(1, 5) = txt_farea.Text
        frm_BUILDING.fg_CAItems.TextMatrix(1, 6) = txt_mvalue.Text
        frm_BUILDING.fg_CAItems.TextMatrix(1, 7) = txt_drate.Text
        frm_BUILDING.fg_CAItems.TextMatrix(1, 8) = txt_dcost.Text
        frm_BUILDING.fg_CAItems.TextMatrix(1, 9) = txt_dmvalue.Text
        frm_BUILDING.fg_CAItems.TextMatrix(1, 10) = txt_alevel.Text
        frm_BUILDING.fg_CAItems.TextMatrix(1, 11) = txt_avalue.Text
    Else
        frm_BUILDING.fg_CAItems.AddItem ""
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 1) = txt_desc.Text
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 2) = txt_bucc.Text
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 3) = txt_brate.Text
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 4) = txt_buvalue.Text
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 5) = txt_farea.Text
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 6) = txt_mvalue.Text
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 7) = txt_drate.Text
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 8) = txt_dcost.Text
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 9) = txt_dmvalue.Text
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 10) = txt_alevel.Text
        frm_BUILDING.fg_CAItems.TextMatrix((frm_BUILDING.fg_CAItems.Rows - 1), 11) = txt_avalue.Text
    End If
End If

Call frm_BUILDING.Get_PAssessment
Unload Me

End Sub

Private Sub Form_Load()

'txt_bucc.Text = frm_BUILDING.txt_bucc.Text
txt_brate.Text = 40

End Sub

Private Sub txt_alevel_LostFocus()
    txt_avalue.Text = Nearten(Val(txt_dmvalue.Text) * (Val(txt_alevel.Text) / 100))
End Sub

Private Sub txt_brate_LostFocus()
    txt_buvalue.Text = Val(txt_bucc.Text) * (Val(txt_brate.Text) / 100)
End Sub

Private Sub txt_desc_Change()
    txt_desc.Text = StrConv(txt_desc.Text, vbProperCase)
End Sub

Private Sub txt_drate_LostFocus()
    txt_dcost.Text = Nearten(Val(txt_mvalue.Text) * (Val(txt_drate.Text) / 100))
    txt_dmvalue.Text = Val(txt_mvalue.Text) - Val(txt_dcost.Text)
End Sub

Private Sub txt_farea_LostFocus()
    txt_mvalue.Text = Nearten(Val(txt_buvalue.Text) * Val(txt_farea.Text))
End Sub
