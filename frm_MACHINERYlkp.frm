VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_MACHINERYlkp 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "MACHINERY lookup"
   ClientHeight    =   6195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6195
   ScaleWidth      =   11985
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmb_search 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frm_MACHINERYlkp.frx":0000
      Left            =   840
      List            =   "frm_MACHINERYlkp.frx":000D
      TabIndex        =   9
      Top             =   150
      Width           =   1815
   End
   Begin VB.CommandButton cmd_td 
      Caption         =   "Change TD"
      Height          =   405
      Left            =   8760
      TabIndex        =   6
      Top             =   5580
      Width           =   1440
   End
   Begin VB.CommandButton cmd_pin 
      Caption         =   "Change PIN"
      Height          =   405
      Left            =   7320
      TabIndex        =   5
      Top             =   5580
      Width           =   1440
   End
   Begin VB.CommandButton cmd_ok 
      Caption         =   "OK"
      Height          =   405
      Left            =   10320
      TabIndex        =   4
      Top             =   5565
      Width           =   1440
   End
   Begin VB.TextBox txt_search 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   2685
      TabIndex        =   0
      Top             =   135
      Width           =   3450
   End
   Begin VB.ComboBox cmb_sort 
      Height          =   315
      ItemData        =   "frm_MACHINERYlkp.frx":0020
      Left            =   825
      List            =   "frm_MACHINERYlkp.frx":002A
      TabIndex        =   3
      Top             =   5565
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.CommandButton cmd_sort 
      Caption         =   "Sort Now"
      Height          =   315
      Left            =   2685
      TabIndex        =   2
      Top             =   5565
      Visible         =   0   'False
      Width           =   945
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid FG_Machinery 
      Height          =   4875
      Left            =   225
      TabIndex        =   1
      Top             =   600
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   8599
      _Version        =   393216
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Search"
      Height          =   195
      Left            =   225
      TabIndex        =   8
      Top             =   210
      Width           =   510
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Sort by"
      Height          =   195
      Left            =   225
      TabIndex        =   7
      Top             =   5655
      Visible         =   0   'False
      Width           =   495
   End
End
Attribute VB_Name = "frm_MACHINERYlkp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_ok_Click()

If FG_Machinery.TextMatrix(1, 1) <> "" Then
    If Len(FG_Machinery.TextMatrix(FG_Machinery.Row, 1)) > 23 Then
        frm_MACHINERY.cmb_status.Text = "Not Owned"
        'frm_MACHINERY.txt_pin.Mask = pMask & ".####.###.(##).####"
        'frm_MACHINERY.txt_opin.Mask = pMask & ".###.##.(###).####"
    Else
        frm_MACHINERY.cmb_status.Text = "Owned"
        'frm_MACHINERY.txt_pin.Mask = pMask & ".####.###.##.####"
        'frm_MACHINERY.txt_opin.Mask = pMask & ".###.##.###.####"
    End If

    Call frm_MACHINERY.cmb_status_Click

    frm_MACHINERY.txt_pin.Text = FG_Machinery.TextMatrix(FG_Machinery.Row, 1)
    frm_MACHINERY.txt_arp.Text = FG_Machinery.TextMatrix(FG_Machinery.Row, 2)

    Call frm_MACHINERY.txt_arp_LostFocus

    Unload Me

    frm_MACHINERY.txt_pin.SetFocus
End If

End Sub

Private Sub cmd_pin_Click()

Dim lnew As String
Dim RS_PIN As ADODB.Recordset

lnew = InputBox("Change " & FG_Machinery.TextMatrix(FG_Machinery.Row, 1) & " to", "Change PIN")

If lnew <> "" Then
    Set RS_PIN = New ADODB.Recordset
    RS_PIN.Open "UPDATE tblmachinery SET tblmachinery.m_pin = '" & lnew & "'" & _
        " WHERE (((tblmachinery.m_pin)='" & FG_Machinery.TextMatrix(FG_Machinery.Row, 1) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_PIN = Nothing

Call txt_search_Change

End Sub

Private Sub cmd_sort_Click()

'If cmb_sort.Text = "Descending" Then
'    Call Get_Init(FG_Machinery.TextMatrix(0, FG_Machinery.Col), 2)
'Else
'    Call Get_Init(FG_Machinery.TextMatrix(0, FG_Machinery.Col), 1)
'End If

End Sub

Private Sub cmd_td_Click()

Dim lnew As String
Dim RS_TD As ADODB.Recordset

lnew = InputBox("Change " & FG_Machinery.TextMatrix(FG_Machinery.Row, 2) & " to", "Change TD")

If lnew <> "" Then
    Set RS_TD = New ADODB.Recordset
    RS_TD.Open "UPDATE tblmachinery SET tblmachinery.m_arp = '" & lnew & "'" & _
        " WHERE (((tblmachinery.m_arp)='" & FG_Machinery.TextMatrix(FG_Machinery.Row, 2) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_TD = Nothing

Call txt_search_Change

End Sub

Private Sub Form_Load()

cmb_search.Text = "Name"
Call Get_Null

End Sub

Private Sub Get_Null()

Dim RS_Null As ADODB.Recordset

Set RS_Null = New ADODB.Recordset
RS_Null.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_avalue, tblmachinery.m_mvalue, tblmachinery.m_tcode, tblmachinery.m_status, tblmachinery.m_tax, tblmachinery.m_ctrlno" & _
    " FROM tblmachinery LEFT JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
    " Where (((tblmachinery.m_owner) Is Null)) Or (((tblmachinery.m_arp) Is Null)) Or (((tblmachinery.m_tcode) Is Null))" & _
    " ORDER BY tblmachinery.m_pin", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Null.EOF Then
    Set FG_Machinery.DataSource = RS_Null
    Call Get_Update
Else
    Call Get_Init
End If

Set RS_Null = Nothing

End Sub

Private Sub Get_Init()

FG_Machinery.Clear
FG_Machinery.Rows = 2
FG_Machinery.Cols = 10

FG_Machinery.ColAlignment(4) = 6
FG_Machinery.ColAlignment(5) = 6

FG_Machinery.ColWidth(0) = 200
FG_Machinery.ColWidth(1) = 1800
FG_Machinery.ColWidth(2) = 1500
FG_Machinery.ColWidth(3) = 2500
FG_Machinery.ColWidth(4) = 1500
FG_Machinery.ColWidth(5) = 1500
FG_Machinery.ColWidth(6) = 1000
FG_Machinery.ColWidth(7) = 1000
FG_Machinery.ColWidth(8) = 1000
FG_Machinery.ColWidth(9) = 800

FG_Machinery.TextMatrix(0, 1) = "PIN"
FG_Machinery.TextMatrix(0, 2) = "TD"
FG_Machinery.TextMatrix(0, 3) = "Owner"
FG_Machinery.TextMatrix(0, 4) = "A-Value"
FG_Machinery.TextMatrix(0, 5) = "M-Value"
FG_Machinery.TextMatrix(0, 6) = "T-Code"
FG_Machinery.TextMatrix(0, 7) = "Status"
FG_Machinery.TextMatrix(0, 8) = "Taxable"
FG_Machinery.TextMatrix(0, 9) = "ID"

End Sub

Private Sub Get_Update()

FG_Machinery.ColAlignment(4) = 6
FG_Machinery.ColAlignment(5) = 6

FG_Machinery.ColWidth(0) = 200
FG_Machinery.ColWidth(1) = 1800
FG_Machinery.ColWidth(2) = 1500
FG_Machinery.ColWidth(3) = 2500
FG_Machinery.ColWidth(4) = 1500
FG_Machinery.ColWidth(5) = 1500
FG_Machinery.ColWidth(6) = 1000
FG_Machinery.ColWidth(7) = 1000
FG_Machinery.ColWidth(8) = 1000
FG_Machinery.ColWidth(9) = 800

FG_Machinery.TextMatrix(0, 1) = "PIN"
FG_Machinery.TextMatrix(0, 2) = "TD"
FG_Machinery.TextMatrix(0, 3) = "Owner"
FG_Machinery.TextMatrix(0, 4) = "A-Value"
FG_Machinery.TextMatrix(0, 5) = "M-Value"
FG_Machinery.TextMatrix(0, 6) = "T-Code"
FG_Machinery.TextMatrix(0, 7) = "Status"
FG_Machinery.TextMatrix(0, 8) = "Taxable"
FG_Machinery.TextMatrix(0, 9) = "ID"

End Sub

Private Sub txt_search_Change()

'If txt_search.Text = "" Then
'    Call Get_Init
'End If

End Sub

Private Sub Get_Name()

Dim RS_Machinery As ADODB.Recordset

Set RS_Machinery = New ADODB.Recordset

Select Case cmb_search.Text
    Case "Name"
        RS_Machinery.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_avalue, tblmachinery.m_mvalue, tblmachinery.m_tcode, tblmachinery.m_status, tblmachinery.m_tax, tblmachinery.m_ctrlno" & _
            " FROM tblmachinery LEFT JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
            " WHERE (((tblmachinery.m_owner) Like '" & txt_search.Text & "%'))" & _
            " ORDER BY tblmachinery.m_owner", oCon_Svr, adOpenStatic, adLockReadOnly
    Case "TD"
        RS_Machinery.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_avalue, tblmachinery.m_mvalue, tblmachinery.m_tcode, tblmachinery.m_status, tblmachinery.m_tax, tblmachinery.m_ctrlno" & _
            " FROM tblmachinery LEFT JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
            " WHERE (((tblmachinery.m_arp) Like '%" & txt_search.Text & "%'))" & _
            " ORDER BY tblmachinery.m_arp", oCon_Svr, adOpenStatic, adLockReadOnly
    Case "PIN"
        RS_Machinery.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_avalue, tblmachinery.m_mvalue, tblmachinery.m_tcode, tblmachinery.m_status, tblmachinery.m_tax, tblmachinery.m_ctrlno" & _
            " FROM tblmachinery LEFT JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
            " WHERE (((tblmachinery.m_pin) Like '%" & txt_search.Text & "%'))" & _
            " ORDER BY tblmachinery.m_pin", oCon_Svr, adOpenStatic, adLockReadOnly
End Select

If Not RS_Machinery.EOF Then
    Set FG_Machinery.DataSource = RS_Machinery
    Call Get_Update
Else
    Call Get_Init
End If

Set RS_Machinery = Nothing

End Sub

Private Sub txt_search_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    Call Get_Name
End If

End Sub
