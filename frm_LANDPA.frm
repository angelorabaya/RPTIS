VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frm_LANDPA 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Property Assessment"
   ClientHeight    =   2250
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4530
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2250
   ScaleWidth      =   4530
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmb_ause 
      Height          =   315
      ItemData        =   "frm_LANDPA.frx":0000
      Left            =   1620
      List            =   "frm_LANDPA.frx":000D
      TabIndex        =   0
      Top             =   165
      Width           =   2745
   End
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   375
      Left            =   3240
      TabIndex        =   4
      Top             =   1710
      Width           =   1110
   End
   Begin MSForms.TextBox txt_mvalue 
      Height          =   330
      Left            =   1620
      TabIndex        =   1
      Top             =   540
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_alevel 
      Height          =   330
      Left            =   1620
      TabIndex        =   2
      Top             =   915
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_avalue 
      Height          =   330
      Left            =   1620
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   1305
      Width           =   2730
      VariousPropertyBits=   746604575
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Assessed Value"
      Height          =   195
      Left            =   180
      TabIndex        =   8
      Top             =   1365
      Width           =   1125
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Assessment Level"
      Height          =   195
      Left            =   180
      TabIndex        =   7
      Top             =   960
      Width           =   1275
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Market Value"
      Height          =   195
      Left            =   180
      TabIndex        =   6
      Top             =   600
      Width           =   945
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Actual Use"
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   225
      Width           =   780
   End
End
Attribute VB_Name = "frm_LANDPA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmb_ause_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    If cmb_ause.Text <> "" Then
        txt_mvalue.SetFocus
    End If
End If

End Sub

Private Sub cmd_add_Click()

Dim i As Long

If cmb_ause.Text <> "" And txt_mvalue.Text <> "" And txt_alevel.Text <> "" Then
    For i = 1 To 4
        If frm_LAND.fg_PA.TextMatrix(i, 1) = "" Then
            frm_LAND.fg_PA.TextMatrix(i, 1) = cmb_ause.Text
            frm_LAND.fg_PA.TextMatrix(i, 2) = txt_mvalue.Text
            frm_LAND.fg_PA.TextMatrix(i, 3) = txt_alevel.Text
            frm_LAND.fg_PA.TextMatrix(i, 4) = txt_avalue.Text
            
            Call frm_LAND.Get_PAssTot
        
            Exit For
        End If
    Next
End If

Unload Me

End Sub

Private Sub txt_alevel_LostFocus()
    
txt_avalue.Text = Round((Val(txt_mvalue) * (Val(txt_alevel) / 100)), 2)

End Sub
