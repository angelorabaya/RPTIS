VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_LANDMLIST 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Memoranda List"
   ClientHeight    =   2805
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2805
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_memo 
      Height          =   2460
      Left            =   135
      TabIndex        =   0
      Top             =   135
      Width           =   4410
      _ExtentX        =   7779
      _ExtentY        =   4339
      _Version        =   393216
      AllowBigSelection=   0   'False
      FocusRect       =   2
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
End
Attribute VB_Name = "frm_LANDMLIST"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub fg_memo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If pOwnerLkp = 1 Then
        If frm_LAND.txt_memo.Text = "" Then
            frm_LAND.txt_memo.Text = fg_memo.TextMatrix(fg_memo.Row, fg_memo.Col)
        Else
            frm_LAND.txt_memo.Text = frm_LAND.txt_memo.Text & " " & fg_memo.TextMatrix(fg_memo.Row, fg_memo.Col)
        End If
    End If
    If pOwnerLkp = 2 Then
        If frm_BUILDING.txt_memo.Text = "" Then
            frm_BUILDING.txt_memo.Text = fg_memo.TextMatrix(fg_memo.Row, fg_memo.Col)
        Else
            frm_BUILDING.txt_memo.Text = frm_BUILDING.txt_memo.Text & " " & fg_memo.TextMatrix(fg_memo.Row, fg_memo.Col)
        End If
    End If
    Unload Me
End If
End Sub

Private Sub Form_Load()

Dim RS_Memo As ADODB.Recordset

Set RS_Memo = New ADODB.Recordset
RS_Memo.Open "SELECT tblmemoranda.memo_desc" & _
    " From tblmemoranda" & _
    " ORDER BY tblmemoranda.memo_desc", oCon_Svr, adOpenStatic, adLockReadOnly

Set fg_memo.DataSource = RS_Memo

Set RS_Memo = Nothing

fg_memo.ColWidth(0) = 200
fg_memo.ColWidth(1) = 4000
fg_memo.TextMatrix(0, 1) = "Description"

End Sub
