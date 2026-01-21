VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_TranReview 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Review Completed Transaction"
   ClientHeight    =   5895
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6525
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5895
   ScaleWidth      =   6525
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_new 
      Caption         =   "Show"
      Height          =   255
      Left            =   5010
      TabIndex        =   7
      Top             =   5430
      Width           =   1305
   End
   Begin VB.CommandButton cmd_old 
      Caption         =   "Show"
      Height          =   255
      Left            =   5010
      TabIndex        =   6
      Top             =   3195
      Width           =   1305
   End
   Begin VB.TextBox txt_desc 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   585
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   480
      Width           =   5670
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_old 
      Height          =   1680
      Left            =   240
      TabIndex        =   2
      Top             =   1515
      Width           =   6075
      _ExtentX        =   10716
      _ExtentY        =   2963
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_new 
      Height          =   1680
      Left            =   240
      TabIndex        =   4
      Top             =   3750
      Width           =   6075
      _ExtentX        =   10716
      _ExtentY        =   2963
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label Label2 
      BackColor       =   &H00800000&
      Caption         =   "New PIN(s)"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   240
      TabIndex        =   5
      Top             =   3525
      Width           =   6075
   End
   Begin VB.Label Label20 
      BackColor       =   &H00800000&
      Caption         =   "Previous PIN(s)"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   240
      TabIndex        =   3
      Top             =   1290
      Width           =   6075
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Type of Transaction"
      Height          =   195
      Left            =   240
      TabIndex        =   0
      Top             =   210
      Width           =   1425
   End
End
Attribute VB_Name = "frm_TranReview"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_new_Click()

If fg_new.TextMatrix(fg_new.Row, 1) <> "" Then
    Select Case fg_new.TextMatrix(fg_new.Row, 1)
        Case "Land"
            frm_LAND.Show
            frm_LAND.txt_pin.Text = fg_new.TextMatrix(fg_new.Row, 2)
            frm_LAND.txt_arp.Text = fg_new.TextMatrix(fg_new.Row, 3)
            Call frm_LAND.txt_arp_LostFocus
        Case "Building"
            frm_BUILDING.Show
            If Len(fg_new.TextMatrix(fg_new.Row, 2)) > 23 Then
                frm_BUILDING.cmb_status.Text = "Not Owned"
            Else
                frm_BUILDING.cmb_status.Text = "Owned"
            End If
            Call frm_BUILDING.cmb_status_Click
            frm_BUILDING.txt_pin.Text = fg_new.TextMatrix(fg_new.Row, 2)
            frm_BUILDING.txt_arp.Text = fg_new.TextMatrix(fg_new.Row, 3)
            Call frm_BUILDING.txt_arp_LostFocus
        Case "Machinery"
            frm_MACHINERY.Show
            If Len(fg_new.TextMatrix(fg_new.Row, 2)) > 23 Then
                frm_MACHINERY.cmb_status.Text = "Not Owned"
            Else
                frm_MACHINERY.cmb_status.Text = "Owned"
            End If
            Call frm_MACHINERY.cmb_status_Click
            frm_MACHINERY.txt_pin.Text = fg_new.TextMatrix(fg_new.Row, 2)
            frm_MACHINERY.txt_arp.Text = fg_new.TextMatrix(fg_new.Row, 3)
            Call frm_MACHINERY.txt_arp_LostFocus
    End Select
End If

End Sub

Private Sub cmd_old_Click()

If fg_old.TextMatrix(fg_old.Row, 1) <> "" Then
    Select Case fg_old.TextMatrix(fg_old.Row, 1)
        Case "Land"
            frm_LAND.Show
            frm_LAND.txt_pin.Text = fg_old.TextMatrix(fg_old.Row, 2)
            frm_LAND.txt_arp.Text = fg_old.TextMatrix(fg_old.Row, 3)
            Call frm_LAND.txt_arp_LostFocus
        Case "Building"
            frm_BUILDING.Show
            If Len(fg_old.TextMatrix(fg_old.Row, 2)) > 23 Then
                frm_BUILDING.cmb_status.Text = "Not Owned"
            Else
                frm_BUILDING.cmb_status.Text = "Owned"
            End If
            Call frm_BUILDING.cmb_status_Click
            frm_BUILDING.txt_pin.Text = fg_old.TextMatrix(fg_old.Row, 2)
            frm_BUILDING.txt_arp.Text = fg_old.TextMatrix(fg_old.Row, 3)
            Call frm_BUILDING.txt_arp_LostFocus
        Case "Machinery"
            frm_MACHINERY.Show
            If Len(fg_old.TextMatrix(fg_old.Row, 2)) > 23 Then
                frm_MACHINERY.cmb_status.Text = "Not Owned"
            Else
                frm_MACHINERY.cmb_status.Text = "Owned"
            End If
            Call frm_MACHINERY.cmb_status_Click
            frm_MACHINERY.txt_pin.Text = fg_old.TextMatrix(fg_old.Row, 2)
            frm_MACHINERY.txt_arp.Text = fg_old.TextMatrix(fg_old.Row, 3)
            Call frm_MACHINERY.txt_arp_LostFocus
    End Select
End If

End Sub

Private Sub Form_Load()
    'get type of transaction
    txt_desc.Text = frm_Transactions.fg_Done.TextMatrix(frm_Transactions.fg_Done.Row, 5)

    Call Populate_Previous
    Call Populate_New
End Sub

Private Sub Populate_Previous()

Dim RS_Old As ADODB.Recordset

'get old pins
Set RS_Old = New ADODB.Recordset
RS_Old.Open "SELECT tbltranold.to_category, tbltranold.to_pin, tbltranold.to_td" & _
    " From tbltranold" & _
    " Where (((tbltranold.to_lnkctrlno) = " & frm_Transactions.fg_Done.TextMatrix(frm_Transactions.fg_Done.Row, 6) & "))" & _
    " ORDER BY tbltranold.to_ctrlno DESC", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Old.EOF Then
    Set fg_old.DataSource = RS_Old
    Call Get_PUpdate
Else
    Call Get_PInit
End If

Set RS_Old = Nothing

End Sub

Private Sub Populate_New()

Dim RS_New As ADODB.Recordset

'get new pins
Set RS_New = New ADODB.Recordset
RS_New.Open "SELECT tbltrannew.tn_category, tbltrannew.tn_pin, tbltrannew.tn_td" & _
    " From tbltrannew" & _
    " Where (((tbltrannew.tn_lnkctrlno) = " & frm_Transactions.fg_Done.TextMatrix(frm_Transactions.fg_Done.Row, 6) & "))" & _
    " ORDER BY tbltrannew.tn_ctrlno DESC", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_New.EOF Then
    Set fg_new.DataSource = RS_New
    Call Get_NUpdate
Else
    Call Get_NInit
End If

Set RS_New = Nothing

End Sub

Private Sub Get_PInit()

fg_old.Cols = 4
fg_old.Rows = 2

fg_old.ColWidth(0) = 200
fg_old.ColWidth(1) = 1000
fg_old.ColWidth(2) = 2500
fg_old.ColWidth(3) = 1700

fg_old.TextMatrix(0, 1) = "Category"
fg_old.TextMatrix(0, 2) = "PIN"
fg_old.TextMatrix(0, 3) = "TD"

End Sub

Private Sub Get_PUpdate()

fg_old.ColWidth(0) = 200
fg_old.ColWidth(1) = 1000
fg_old.ColWidth(2) = 2500
fg_old.ColWidth(3) = 1700

fg_old.TextMatrix(0, 1) = "Category"
fg_old.TextMatrix(0, 2) = "PIN"
fg_old.TextMatrix(0, 3) = "TD"

End Sub

Private Sub Get_NInit()

fg_new.Cols = 4
fg_new.Rows = 2

fg_new.ColWidth(0) = 200
fg_new.ColWidth(1) = 1000
fg_new.ColWidth(2) = 2500
fg_new.ColWidth(3) = 1700

fg_new.TextMatrix(0, 1) = "Category"
fg_new.TextMatrix(0, 2) = "PIN"
fg_new.TextMatrix(0, 3) = "TD"

End Sub

Private Sub Get_NUpdate()

fg_new.ColWidth(0) = 200
fg_new.ColWidth(1) = 1000
fg_new.ColWidth(2) = 2500
fg_new.ColWidth(3) = 1700

fg_new.TextMatrix(0, 1) = "Category"
fg_new.TextMatrix(0, 2) = "PIN"
fg_new.TextMatrix(0, 3) = "TD"

End Sub
