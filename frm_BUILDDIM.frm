VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frm_BUILDDIM 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Add Floor Area"
   ClientHeight    =   1950
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   3045
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1950
   ScaleWidth      =   3045
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txt_unit 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   1170
      TabIndex        =   2
      Top             =   960
      Width           =   1695
   End
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   1020
      TabIndex        =   4
      Top             =   1425
      Width           =   900
   End
   Begin VB.CommandButton cmd_save 
      Caption         =   "Save"
      Height          =   345
      Left            =   1965
      TabIndex        =   3
      Top             =   1425
      Width           =   900
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Unit"
      Height          =   195
      Left            =   180
      TabIndex        =   7
      Top             =   1020
      Width           =   285
   End
   Begin MSForms.TextBox txt_floor 
      Height          =   330
      Left            =   1170
      TabIndex        =   0
      Top             =   180
      Width           =   1695
      VariousPropertyBits=   750798875
      Size            =   "2990;582"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_area 
      Height          =   330
      Left            =   1170
      TabIndex        =   1
      Top             =   570
      Width           =   1695
      VariousPropertyBits=   750798875
      Size            =   "2990;582"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Area/Volume"
      Height          =   195
      Left            =   180
      TabIndex        =   6
      Top             =   630
      Width           =   930
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Floor"
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   240
      Width           =   345
   End
End
Attribute VB_Name = "frm_BUILDDIM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub cmd_save_Click()

Dim i As Long
Dim lflag As String

lflag = "F"

If txt_area.Text <> "" Then 'txt_floor.Text <> "" And txt_area.Text <> "" Then
    'If frm_BUILDING.txt_nstorey.Text <> "" Then
        'If Val(txt_floor.Text) <= Val(frm_BUILDING.txt_nstorey.Text) Then
            If frm_BUILDING.fg_Dimension.TextMatrix(1, 1) = "" Then
                frm_BUILDING.fg_Dimension.TextMatrix(1, 1) = IIf(txt_floor.Text <> "", txt_floor.Text, "0")
                frm_BUILDING.fg_Dimension.TextMatrix(1, 2) = txt_area.Text
                frm_BUILDING.fg_Dimension.TextMatrix(1, 3) = txt_unit.Text
            Else
                'For i = 1 To (frm_BUILDING.fg_Dimension.Rows - 1)
                '    If frm_BUILDING.fg_Dimension.TextMatrix(i, 1) = txt_floor.Text Then
                '        lflag = "T"
                '        Exit For
                '    End If
                'Next
                
                If lflag = "F" Then
                    frm_BUILDING.fg_Dimension.AddItem ""
                    frm_BUILDING.fg_Dimension.TextMatrix((frm_BUILDING.fg_Dimension.Rows - 1), 1) = IIf(txt_floor.Text <> "", txt_floor.Text, "0")
                    frm_BUILDING.fg_Dimension.TextMatrix((frm_BUILDING.fg_Dimension.Rows - 1), 2) = txt_area.Text
                    frm_BUILDING.fg_Dimension.TextMatrix((frm_BUILDING.fg_Dimension.Rows - 1), 3) = txt_unit.Text
                End If
            End If
        'End If
    'End If
End If

Call frm_BUILDING.Get_AreaTot

txt_floor.Text = ""
txt_area.Text = ""
'txt_unit.Text = ""
txt_floor.SetFocus

End Sub

Private Sub Form_Load()

txt_unit.Text = "sq. m."

End Sub

Private Sub txt_unit_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub
