VERSION 5.00
Begin VB.Form frm_BUILDAITEMS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Additional Items"
   ClientHeight    =   1215
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4620
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1215
   ScaleWidth      =   4620
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   2640
      TabIndex        =   2
      Top             =   675
      Width           =   900
   End
   Begin VB.CommandButton cmd_save 
      Caption         =   "Save"
      Height          =   345
      Left            =   3540
      TabIndex        =   1
      Top             =   675
      Width           =   900
   End
   Begin VB.ComboBox cmb_items 
      Height          =   315
      Left            =   690
      TabIndex        =   0
      Top             =   225
      Width           =   3750
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Item"
      Height          =   180
      Left            =   165
      TabIndex        =   3
      Top             =   285
      Width           =   300
   End
End
Attribute VB_Name = "frm_BUILDAITEMS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmb_items_KeyPress(KeyAscii As Integer)

Dim llngRet As Long
Dim lstrFind As String
Dim objcb As New ComboClass
  
If KeyAscii >= 33 And KeyAscii <= 126 Then
    If cmb_items.SelLength = 0 Then
       lstrFind = cmb_items.Text & Chr(KeyAscii)
    Else
       lstrFind = Left$(cmb_items.Text, cmb_items.SelStart) & Chr(KeyAscii)
    End If
    llngRet = objcb.WinCBFindString(cmb_items.hwnd, lstrFind, False)
    If llngRet <> -1 Then
       cmb_items.ListIndex = llngRet
       cmb_items.SelStart = Len(lstrFind)
       cmb_items.SelLength = Len(cmb_items.Text) - cmb_items.SelStart
       KeyAscii = 0
    Else
        cmb_items = ""
        cmb_items.SelStart = 0
        cmb_items.SelLength = Len(cmb_items.Text) - cmb_items.SelStart
        KeyAscii = 0
    End If
End If

If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub cmd_save_Click()

Dim i As Long
Dim lflag As String

lflag = "F"
If cmb_items.Text <> "" Then
    If frm_BUILDING.fg_AItems.TextMatrix(1, 1) = "" Then
        frm_BUILDING.fg_AItems.TextMatrix(1, 1) = cmb_items.Text
    Else
        For i = 1 To (frm_BUILDING.fg_AItems.Rows - 1)
            If frm_BUILDING.fg_AItems.TextMatrix(i, 1) = cmb_items.Text Then
                lflag = "T"
                Exit For
            End If
        Next
        
        If lflag = "F" Then
            frm_BUILDING.fg_AItems.AddItem ""
            frm_BUILDING.fg_AItems.TextMatrix((frm_BUILDING.fg_AItems.Rows - 1), 1) = cmb_items.Text
        End If
    End If
End If

cmb_items.Text = ""
cmb_items.SetFocus

End Sub

Private Sub Form_Load()

Call Populate_Items

End Sub

Private Sub Populate_Items()

Dim RS_Items As ADODB.Recordset

Set RS_Items = New ADODB.Recordset
RS_Items.Open "SELECT tblamaterials.am_desc" & _
    " From tblamaterials" & _
    " ORDER BY tblamaterials.am_desc", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Items.EOF

    cmb_items.AddItem RS_Items("am_desc")

    RS_Items.MoveNext
Loop

Set RS_Items = Nothing

End Sub
