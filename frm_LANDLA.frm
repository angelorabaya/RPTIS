VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form frm_LANDLA 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Land Appraisal"
   ClientHeight    =   6030
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6030
   ScaleWidth      =   4800
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txt_vadj 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   1815
      TabIndex        =   10
      Top             =   3405
      Width           =   2730
   End
   Begin VB.TextBox txt_padj 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   1815
      TabIndex        =   9
      Top             =   3015
      Width           =   2730
   End
   Begin VB.ComboBox cmb_actualuse 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frm_LANDLA.frx":0000
      Left            =   1815
      List            =   "frm_LANDLA.frx":0002
      TabIndex        =   12
      Top             =   4215
      Width           =   2745
   End
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   375
      Left            =   3435
      TabIndex        =   15
      Top             =   5475
      Width           =   1110
   End
   Begin VB.ComboBox cmb_class 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frm_LANDLA.frx":0004
      Left            =   1830
      List            =   "frm_LANDLA.frx":0006
      TabIndex        =   0
      ToolTipText     =   "Press F1 for Lookup"
      Top             =   225
      Width           =   2745
   End
   Begin MSForms.TextBox txt_pci 
      Height          =   330
      Left            =   3600
      TabIndex        =   3
      Top             =   990
      Width           =   960
      VariousPropertyBits=   751847449
      BorderStyle     =   1
      Size            =   "1693;582"
      Value           =   "10"
      SpecialEffect   =   0
      FontEffects     =   1073750016
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.CheckBox cb_cref 
      Height          =   345
      Left            =   1830
      TabIndex        =   2
      Top             =   1005
      Width           =   1575
      VariousPropertyBits=   1015023641
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "2778;609"
      Value           =   "0"
      Caption         =   "Corner Influence"
      SpecialEffect   =   0
      FontEffects     =   1073750016
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_hectares 
      Height          =   330
      Left            =   3600
      TabIndex        =   5
      Top             =   1395
      Width           =   960
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "1693;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      Caption         =   "H"
      Height          =   195
      Left            =   3345
      TabIndex        =   28
      Top             =   1470
      Width           =   120
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      Caption         =   "Assessed Value"
      Height          =   195
      Left            =   165
      TabIndex        =   27
      Top             =   5070
      Width           =   1125
   End
   Begin MSForms.TextBox txt_avalue 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   0
      EndProperty
      Height          =   330
      Left            =   1815
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   4995
      Width           =   2730
      VariousPropertyBits=   746604575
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
      TabIndex        =   26
      Top             =   4665
      Width           =   1275
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Actual Use"
      Height          =   195
      Left            =   165
      TabIndex        =   25
      Top             =   4275
      Width           =   780
   End
   Begin MSForms.TextBox txt_alevel 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   0
      EndProperty
      Height          =   330
      Left            =   1815
      TabIndex        =   13
      Top             =   4605
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Adjustment Factors"
      Height          =   195
      Left            =   165
      TabIndex        =   24
      Top             =   2715
      Width           =   1350
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "% Adjustment"
      Height          =   195
      Left            =   165
      TabIndex        =   23
      Top             =   3105
      Width           =   945
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Value Adjustment"
      Height          =   195
      Left            =   165
      TabIndex        =   22
      Top             =   3510
      Width           =   1230
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Market Value"
      Height          =   195
      Left            =   165
      TabIndex        =   21
      Top             =   3885
      Width           =   945
   End
   Begin MSForms.TextBox txt_mvalue 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   0
      EndProperty
      Height          =   330
      Left            =   1815
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   3810
      Width           =   2730
      VariousPropertyBits=   746604575
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_afactors 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   0
      EndProperty
      Height          =   330
      Left            =   1815
      TabIndex        =   8
      Top             =   2610
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_bmarketvalue 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   0
      EndProperty
      Height          =   330
      Left            =   1815
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   2220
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
      Left            =   1815
      TabIndex        =   6
      Top             =   1815
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_area 
      Height          =   330
      Left            =   1815
      TabIndex        =   4
      Top             =   1395
      Width           =   1455
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "2566;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_sclass 
      Height          =   330
      Left            =   1830
      TabIndex        =   1
      Top             =   615
      Width           =   2730
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4815;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Base Market Value"
      Height          =   195
      Left            =   165
      TabIndex        =   20
      Top             =   2310
      Width           =   1350
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Unit Value"
      Height          =   195
      Left            =   150
      TabIndex        =   19
      Top             =   1875
      Width           =   735
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Area (sq. m)"
      Height          =   195
      Left            =   180
      TabIndex        =   18
      Top             =   1455
      Width           =   840
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Sub-Classification"
      Height          =   195
      Left            =   180
      TabIndex        =   17
      Top             =   690
      Width           =   1245
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Classification"
      Height          =   195
      Left            =   180
      TabIndex        =   16
      Top             =   285
      Width           =   915
   End
End
Attribute VB_Name = "frm_LANDLA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cb_cref_KeyPress(KeyAscii As MSForms.ReturnInteger)

If KeyAscii = 13 Then
    txt_pci.SetFocus
End If

End Sub

Private Sub cmb_actualuse_KeyPress(KeyAscii As Integer)

Dim i As Long
Dim llngRet As Long
Dim lstrFind As String
Dim objcb As New ComboClass
  
If KeyAscii >= 33 And KeyAscii <= 126 Then
    If cmb_actualuse.SelLength = 0 Then
       lstrFind = cmb_actualuse.Text & Chr(KeyAscii)
    Else
       lstrFind = Left$(cmb_actualuse.Text, cmb_actualuse.SelStart) & Chr(KeyAscii)
    End If
    llngRet = objcb.WinCBFindString(cmb_actualuse.hwnd, lstrFind, False)
    If llngRet <> -1 Then
       cmb_actualuse.ListIndex = llngRet
       cmb_actualuse.SelStart = Len(lstrFind)
       cmb_actualuse.SelLength = Len(cmb_actualuse.Text) - cmb_actualuse.SelStart
       KeyAscii = 0
    Else
        cmb_actualuse = ""
        cmb_actualuse.SelStart = 0
        cmb_actualuse.SelLength = Len(cmb_actualuse.Text) - cmb_actualuse.SelStart
        KeyAscii = 0
        pOwnerLkp = 1
    End If
End If

'If KeyAscii = 13 Then
    'For i = 1 To 4
    '    If frm_LAND.fg_PA.TextMatrix(i, 4) = cmb_actualuse.Text Then
    '        txt_alevel.Text = frm_LAND.fg_PA.TextMatrix(i, 5)
    '        Exit For
    '    End If
    'Next
    'If UCase(cmb_actualuse.Text) = "RESIDENTIAL" Then txt_alevel.Text = "10"
    'If UCase(cmb_actualuse.Text) = "AGRICULTURAL" Then txt_alevel.Text = "15"
    
    'txt_alevel.SetFocus
'End If

If KeyAscii = 13 Then
    txt_alevel.SetFocus
End If

End Sub

Private Sub cmb_actualuse_LostFocus()

Select Case cmb_actualuse.Text
    Case "Residential"
        txt_alevel.Text = 10
    Case "Agricultural"
        txt_alevel.Text = 15
End Select
    
End Sub

Private Sub cmb_class_Click()

Call Clear_Flds

End Sub

Private Sub Clear_Flds()

txt_sclass.Text = ""
cb_cref.Value = False
txt_pci.Text = "10"
txt_area.Text = ""
txt_hectares.Text = ""
txt_uvalue.Text = ""
txt_bmarketvalue.Text = ""
txt_afactors.Text = ""
txt_padj.Text = ""
txt_vadj.Text = ""
txt_mvalue.Text = ""
cmb_actualuse.Text = ""
txt_alevel.Text = ""
txt_avalue.Text = ""

End Sub

Private Sub cmb_class_KeyPress(KeyAscii As Integer)

Dim llngRet As Long
Dim lstrFind As String
Dim objcb As New ComboClass
  
If KeyAscii >= 33 And KeyAscii <= 126 Then
    If cmb_class.SelLength = 0 Then
       lstrFind = cmb_class.Text & Chr(KeyAscii)
    Else
       lstrFind = Left$(cmb_class.Text, cmb_class.SelStart) & Chr(KeyAscii)
    End If
    llngRet = objcb.WinCBFindString(cmb_class.hwnd, lstrFind, False)
    If llngRet <> -1 Then
       cmb_class.ListIndex = llngRet
       cmb_class.SelStart = Len(lstrFind)
       cmb_class.SelLength = Len(cmb_class.Text) - cmb_class.SelStart
       KeyAscii = 0
    Else
        cmb_class = ""
        cmb_class.SelStart = 0
        cmb_class.SelLength = Len(cmb_class.Text) - cmb_class.SelStart
        KeyAscii = 0
        pOwnerLkp = 1
    End If
    txt_sclass.Text = ""
    txt_area.Text = ""
    txt_uvalue.Text = ""
    txt_bmarketvalue.Text = ""
    txt_afactors.Text = ""
    txt_padj.Text = ""
    txt_vadj.Text = ""
    txt_mvalue.Text = ""
    cmb_actualuse.Text = ""
    txt_alevel.Text = ""
    txt_hectares.Text = ""
End If

If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub cmb_class_KeyUp(KeyCode As Integer, Shift As Integer)

If KeyCode = 112 Then
    frm_Classification.Show 1, Me
    Call Get_Class
End If

End Sub

Private Sub cmb_class_LostFocus()

Dim RS_Class As ADODB.Recordset

Set RS_Class = New ADODB.Recordset
RS_Class.Open "SELECT tblclassification.c_desc, tblclassification.c_cinfluence, tblclassification.c_measure" & _
    " From tblclassification" & _
    " WHERE (((tblclassification.c_desc)='" & cmb_class.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Class.EOF Then
    If RS_Class("c_cinfluence") = "Y" Then
        cb_cref.Enabled = True
        txt_pci.Enabled = True
    Else
        cb_cref.Enabled = False
        txt_pci.Enabled = False
    End If
    
    If RS_Class("c_measure") = "S" Then
        txt_hectares.Enabled = False
        txt_area.Enabled = True
    Else
        txt_hectares.Enabled = True
        txt_area.Enabled = False
    End If
End If

Set RS_Class = Nothing

End Sub

Private Sub cmd_add_Click()

Dim i As Long

'call lostfocus events for updating
Call txt_uvalue_LostFocus
Call txt_padj_LostFocus
Call txt_alevel_LostFocus

For i = 1 To 50
    If pa_LA(i, 1) = "" Then
        pa_LA(i, 1) = cmb_class.Text
        pa_LA(i, 2) = txt_sclass.Text
        pa_LA(i, 3) = txt_area.Text
        pa_LA(i, 4) = txt_uvalue.Text
        pa_LA(i, 5) = txt_bmarketvalue.Text
        pa_LA(i, 6) = txt_afactors.Text
        pa_LA(i, 7) = txt_padj.Text
        pa_LA(i, 8) = txt_vadj.Text
        pa_LA(i, 9) = txt_mvalue.Text
        pa_LA(i, 10) = cmb_actualuse.Text
        pa_LA(i, 11) = txt_alevel.Text
        pa_LA(i, 12) = txt_avalue.Text
        If cb_cref.Value = True Then
            pa_LA(i, 13) = "Yes"
        End If
        Exit For
    End If
Next

Call frm_LAND.Modify_Grids
Unload Me

End Sub

Private Sub Form_Load()

Call Get_Class

End Sub

Private Sub Get_Class()

Dim RS_Class As ADODB.Recordset

Set RS_Class = New ADODB.Recordset
RS_Class.Open "SELECT tblclassification.c_desc" & _
    " From tblclassification" & _
    " ORDER BY tblclassification.c_desc", oCon_Svr, adOpenStatic, adLockReadOnly

cmb_class.Clear
cmb_actualuse.Clear
Do While Not RS_Class.EOF
    cmb_class.AddItem RS_Class("c_desc")
    cmb_actualuse.AddItem RS_Class("c_desc")
    RS_Class.MoveNext
Loop

Set RS_Class = Nothing

End Sub

Private Sub txt_alevel_LostFocus()
    If Val(txt_alevel.Text) <> 0 Then
        txt_avalue.Text = Nearten(Round(Val(txt_mvalue.Text) * (Val(txt_alevel) / 100), 2))
        'txt_avalue.Text = Round(Val(txt_mvalue.Text) * (Val(txt_alevel) / 100), 2)
    Else
        txt_avalue.Text = ""
    End If
End Sub

Private Sub txt_area_LostFocus()
    txt_bmarketvalue.Text = Nearten(Round(Val(txt_area) * Val(txt_uvalue), 2))
    'txt_bmarketvalue.Text = Round(Val(txt_area) * Val(txt_uvalue), 2)
End Sub

Private Sub txt_hectares_LostFocus()

If txt_hectares.Enabled Then
    txt_area.Text = Round(Val(txt_hectares.Text) * 10000, 2)
End If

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
        txt_mvalue.Text = Nearten(Round(Val(txt_bmarketvalue.Text) - Val(txt_vadj.Text), 2))
        
        'txt_vadj.Text = Round(Val(txt_bmarketvalue.Text) * (Val(txt_padj.Text) / 100), 2)
        'txt_mvalue.Text = Round(Val(txt_bmarketvalue.Text) - Val(txt_vadj.Text), 2)
    Else
        txt_vadj.Text = "0"
        txt_mvalue.Text = Val(txt_bmarketvalue.Text)
    End If
End Sub

Private Sub txt_sclass_Change()
    txt_sclass.Text = StrConv(txt_sclass.Text, vbUpperCase)
End Sub

Private Sub txt_uvalue_LostFocus()

Dim lbmv As Currency

If txt_area.Enabled Then
    lbmv = Round(Val(txt_area.Text) * Val(txt_uvalue.Text), 2)
    If cb_cref.Value = True Then  'And cmb_class.Text = "Residential" Then
        txt_bmarketvalue.Text = Nearten(lbmv + (lbmv * (Val(txt_pci.Text) / 100)))
        'txt_bmarketvalue.Text = Round(lbmv + (lbmv * (Val(txt_pci.Text) / 100)), 2)
    Else
        txt_bmarketvalue.Text = Nearten(lbmv)
        'txt_bmarketvalue.Text = lbmv
    End If
Else
    txt_bmarketvalue.Text = Nearten(Round(Val(txt_hectares.Text) * Val(txt_uvalue.Text), 2))
    'txt_bmarketvalue.Text = Round(Val(txt_hectares.Text) * Val(txt_uvalue.Text), 2)
End If
    
End Sub

Private Sub txt_vadj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub
