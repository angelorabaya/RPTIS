VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frm_LANDVA 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Value Adjustment"
   ClientHeight    =   2655
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4620
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2655
   ScaleWidth      =   4620
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   375
      Left            =   3345
      TabIndex        =   5
      Top             =   2145
      Width           =   1110
   End
   Begin MSForms.TextBox txt_bmvalue 
      Height          =   330
      Left            =   1725
      TabIndex        =   0
      Top             =   165
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_afactors 
      Height          =   330
      Left            =   1725
      TabIndex        =   1
      Top             =   555
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_padj 
      Height          =   330
      Left            =   1725
      TabIndex        =   2
      Top             =   945
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_vadj 
      Height          =   330
      Left            =   1725
      TabIndex        =   3
      Top             =   1335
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
      Left            =   1725
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1725
      Width           =   2730
      VariousPropertyBits=   746604575
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Market Value"
      Height          =   195
      Left            =   165
      TabIndex        =   10
      Top             =   1800
      Width           =   945
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Value Adjustment"
      Height          =   195
      Left            =   165
      TabIndex        =   9
      Top             =   1425
      Width           =   1230
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "% Adjustment"
      Height          =   195
      Left            =   165
      TabIndex        =   8
      Top             =   1020
      Width           =   945
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Adjustment Factors"
      Height          =   195
      Left            =   165
      TabIndex        =   7
      Top             =   630
      Width           =   1350
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Base Market Value"
      Height          =   195
      Left            =   165
      TabIndex        =   6
      Top             =   225
      Width           =   1350
   End
End
Attribute VB_Name = "frm_LANDVA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_add_Click()

Dim i As Long

If txt_bmvalue.Text <> "" And txt_padj.Text <> "" Then
    For i = 1 To 4
        If frm_LAND.fg_VA.TextMatrix(i, 1) = "" Then

            frm_LAND.fg_VA.TextMatrix(i, 1) = txt_bmvalue.Text
            frm_LAND.fg_VA.TextMatrix(i, 2) = txt_afactors.Text
            frm_LAND.fg_VA.TextMatrix(i, 3) = txt_padj.Text
            frm_LAND.fg_VA.TextMatrix(i, 4) = txt_vadj.Text
            frm_LAND.fg_VA.TextMatrix(i, 5) = txt_mvalue.Text
            Call frm_LAND.Get_VAdjTot

            Exit For
        End If
    Next
Else
    txt_bmvalue.SetFocus
End If

Unload Me

End Sub

Private Sub txt_padj_Change()
    txt_mvalue.Text = Round((Val(txt_bmvalue.Text) * (Val(txt_padj.Text) / 100)), 2)
End Sub
