VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frm_LANDOI 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Other Improvements"
   ClientHeight    =   4515
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4695
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4515
   ScaleWidth      =   4695
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txt_vadj 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   1785
      TabIndex        =   6
      Top             =   2385
      Width           =   2730
   End
   Begin VB.TextBox txt_padj 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   1785
      TabIndex        =   5
      Top             =   1995
      Width           =   2730
   End
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   375
      Left            =   3405
      TabIndex        =   10
      Top             =   3975
      Width           =   1110
   End
   Begin MSForms.TextBox txt_alevel 
      Height          =   330
      Left            =   1785
      TabIndex        =   8
      Top             =   3180
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      Caption         =   "Assessment Level"
      Height          =   195
      Left            =   165
      TabIndex        =   20
      Top             =   3240
      Width           =   1275
   End
   Begin MSForms.TextBox txt_avalue 
      Height          =   330
      Left            =   1785
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   3570
      Width           =   2730
      VariousPropertyBits=   746604575
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      Caption         =   "Assessed Value"
      Height          =   195
      Left            =   165
      TabIndex        =   19
      Top             =   3645
      Width           =   1125
   End
   Begin MSForms.TextBox txt_afactors 
      Height          =   330
      Left            =   1785
      TabIndex        =   4
      Top             =   1620
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_mvalue 
      Height          =   330
      Left            =   1785
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   2790
      Width           =   2730
      VariousPropertyBits=   746604575
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Market Value"
      Height          =   195
      Left            =   165
      TabIndex        =   18
      Top             =   2865
      Width           =   945
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Value Adjustment"
      Height          =   195
      Left            =   165
      TabIndex        =   17
      Top             =   2490
      Width           =   1230
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "% Adjustment"
      Height          =   195
      Left            =   165
      TabIndex        =   16
      Top             =   2085
      Width           =   945
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Adjustment Factors"
      Height          =   195
      Left            =   165
      TabIndex        =   15
      Top             =   1695
      Width           =   1350
   End
   Begin MSForms.TextBox txt_bmarketvalue 
      Height          =   330
      Left            =   1785
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   1230
      Width           =   2730
      VariousPropertyBits=   746604575
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_uvalue 
      Height          =   330
      Left            =   1785
      TabIndex        =   2
      Top             =   855
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_total 
      Height          =   330
      Left            =   1785
      TabIndex        =   1
      Top             =   480
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Base Market Value"
      Height          =   195
      Left            =   165
      TabIndex        =   14
      Top             =   1320
      Width           =   1350
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Unit Value"
      Height          =   195
      Left            =   165
      TabIndex        =   13
      Top             =   930
      Width           =   735
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Total No."
      Height          =   195
      Left            =   165
      TabIndex        =   12
      Top             =   525
      Width           =   660
   End
   Begin MSForms.TextBox txt_kind 
      Height          =   330
      Left            =   1785
      TabIndex        =   0
      Top             =   105
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Kind"
      Height          =   195
      Left            =   165
      TabIndex        =   11
      Top             =   165
      Width           =   315
   End
End
Attribute VB_Name = "frm_LANDOI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_add_Click()

Dim i As Long

For i = 1 To 50
    If pa_OI(i, 1) = "" Then
        pa_OI(i, 1) = txt_kind.Text
        pa_OI(i, 2) = txt_total.Text
        pa_OI(i, 3) = txt_uvalue.Text
        pa_OI(i, 4) = txt_bmarketvalue.Text
        pa_OI(i, 5) = txt_afactors.Text
        pa_OI(i, 6) = txt_padj.Text
        pa_OI(i, 7) = txt_vadj.Text
        pa_OI(i, 8) = txt_mvalue.Text
        pa_OI(i, 9) = txt_alevel.Text
        pa_OI(i, 10) = txt_avalue.Text
        Exit For
    End If
Next

Call frm_LAND.Modify_Grids
Unload Me

End Sub

Private Sub Form_Load()
    txt_alevel.Text = 15
End Sub

Private Sub txt_alevel_GotFocus()
    txt_alevel.Text = "15"
End Sub

Private Sub txt_alevel_LostFocus()
    If Val(txt_alevel.Text) <> 0 Then
        txt_avalue.Text = Nearten(Round(Val(txt_mvalue.Text) * (Val(txt_alevel) / 100), 2))
        'txt_avalue.Text = Round(Val(txt_mvalue.Text) * (Val(txt_alevel) / 100), 2)
    Else
        txt_avalue.Text = ""
    End If
End Sub

Private Sub txt_kind_Change()
    txt_kind.Text = StrConv(txt_kind.Text, vbProperCase)
    Call Clear_Flds
End Sub

Private Sub Clear_Flds()

txt_total.Text = ""
txt_uvalue.Text = ""
txt_bmarketvalue.Text = ""
txt_afactors.Text = ""
txt_padj.Text = ""
txt_vadj.Text = ""
txt_mvalue.Text = ""
txt_alevel.Text = ""
txt_avalue.Text = ""

End Sub

Private Sub txt_padj_GotFocus()

If txt_afactors.Text <> "" Then
    txt_padj.Text = 100 - Val(txt_afactors.Text)
End If

End Sub

Private Sub txt_padj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_padj_LostFocus()
    If txt_padj.Text <> "0" Then
        txt_vadj.Text = Nearten(Round(Val(txt_bmarketvalue.Text) * (Val(txt_padj.Text) / 100), 2))
        txt_mvalue.Text = Nearten(Val(txt_bmarketvalue.Text) - Val(txt_vadj.Text))
        
        'txt_vadj.Text = Round(Val(txt_bmarketvalue.Text) * (Val(txt_padj.Text) / 100), 2)
        'txt_mvalue.Text = Round(Val(txt_bmarketvalue.Text) - Val(txt_vadj.Text), 2)
    Else
        txt_vadj.Text = 0
        txt_mvalue.Text = Val(txt_bmarketvalue.Text)
    End If
End Sub

Private Sub txt_total_LostFocus()
    txt_bmarketvalue.Text = Nearten(Round(Val(txt_total) * Val(txt_uvalue), 2))
    'txt_bmarketvalue.Text = Round(Val(txt_total) * Val(txt_uvalue), 2)
End Sub

Private Sub txt_uvalue_LostFocus()
    txt_bmarketvalue.Text = Nearten(Round(Val(txt_total) * Val(txt_uvalue), 2))
    'txt_bmarketvalue.Text = Round(Val(txt_total) * Val(txt_uvalue), 2)
End Sub

Private Sub txt_vadj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub
