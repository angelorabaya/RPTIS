VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_BUILDINGlkp 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "BUILDING Lookup"
   ClientHeight    =   6120
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6120
   ScaleWidth      =   11985
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmb_search 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frm_BUILDINGlkp.frx":0000
      Left            =   795
      List            =   "frm_BUILDINGlkp.frx":000D
      TabIndex        =   9
      Top             =   180
      Width           =   1815
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid FG_Building 
      Height          =   4875
      Left            =   180
      TabIndex        =   8
      Top             =   615
      Width           =   11625
      _ExtentX        =   20505
      _ExtentY        =   8599
      _Version        =   393216
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton cmd_sort 
      Caption         =   "Sort Now"
      Height          =   315
      Left            =   2640
      TabIndex        =   7
      Top             =   5580
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.ComboBox cmb_sort 
      Height          =   315
      ItemData        =   "frm_BUILDINGlkp.frx":0020
      Left            =   780
      List            =   "frm_BUILDINGlkp.frx":002A
      TabIndex        =   6
      Top             =   5580
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox txt_search 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   2640
      TabIndex        =   0
      Top             =   150
      Width           =   3735
   End
   Begin VB.CommandButton cmd_ok 
      Caption         =   "OK"
      Height          =   405
      Left            =   10365
      TabIndex        =   3
      Top             =   5535
      Width           =   1440
   End
   Begin VB.CommandButton cmd_pin 
      Caption         =   "Change PIN"
      Height          =   405
      Left            =   7365
      TabIndex        =   2
      Top             =   5550
      Width           =   1440
   End
   Begin VB.CommandButton cmd_td 
      Caption         =   "Change TD"
      Height          =   405
      Left            =   8805
      TabIndex        =   1
      Top             =   5550
      Width           =   1440
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Sort by"
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   5670
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Search"
      Height          =   195
      Left            =   180
      TabIndex        =   4
      Top             =   225
      Width           =   510
   End
End
Attribute VB_Name = "frm_BUILDINGlkp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmd_ok_Click()

If FG_Building.TextMatrix(1, 1) <> "" Then
    If Len(FG_Building.TextMatrix(FG_Building.Row, 1)) > 23 Then
        frm_BUILDING.cmb_status.Text = "Not Owned"
        'frm_BUILDING.txt_pin.Mask = pMask & ".####.###.(##).####"
        'frm_BUILDING.txt_opin.Mask = pMask & ".###.##.(###).####"
    Else
        frm_BUILDING.cmb_status.Text = "Owned"
        'frm_BUILDING.txt_pin.Mask = pMask & ".####.###.##.####"
        'frm_BUILDING.txt_opin.Mask = pMask & ".###.##.###.####"
    End If

    Call frm_BUILDING.cmb_status_Click

    frm_BUILDING.txt_pin.Text = FG_Building.TextMatrix(FG_Building.Row, 1)
    frm_BUILDING.txt_arp.Text = FG_Building.TextMatrix(FG_Building.Row, 2)

    Call frm_BUILDING.txt_arp_LostFocus

    Unload Me
End If

End Sub

Private Sub cmd_pin_Click()

Dim lnew As String
Dim RS_PIN As ADODB.Recordset

lnew = InputBox("Change " & FG_Building.TextMatrix(FG_Building.Row, 1) & " to", "Change PIN")

If lnew <> "" Then
    Set RS_PIN = New ADODB.Recordset
    'RS_PIN.Open "UPDATE building SET building.b_pin = '" & lnew & "'" & _
    '    " WHERE (((building.b_pin)='" & FG_Building.TextMatrix(FG_Building.Row, 1) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    RS_PIN.Open "UPDATE tblbuilding SET tblbuilding.b_pin = '" & lnew & "'" & _
        " WHERE (((tblbuilding.b_ctrlno)=" & FG_Building.TextMatrix(FG_Building.Row, 10) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_PIN = Nothing

Call Get_Name

End Sub

Private Sub cmd_sort_Click()

'If cmb_sort.Text = "Descending" Then
'    Call Get_Init(FG_Building.TextMatrix(0, FG_Building.Col), 2)
'Else
'    Call Get_Init(FG_Building.TextMatrix(0, FG_Building.Col), 1)
'End If

End Sub

Private Sub cmd_td_Click()

Dim lnew As String
Dim RS_TD As ADODB.Recordset

lnew = InputBox("Change " & FG_Building.TextMatrix(FG_Building.Row, 3) & " to", "Change TD")

If lnew <> "" Then
    'Set RS_TD = New ADODB.Recordset
    'RS_TD.Open "UPDATE tblbuilding SET tblbuilding.b_arp = '" & lnew & "'" & _
    '    " WHERE (((tblbuilding.b_arp)='" & FG_Building.TextMatrix(FG_Building.Row, 2) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    Set RS_TD = New ADODB.Recordset
    RS_TD.Open "UPDATE tblbuilding SET tblbuilding.b_arp = '" & lnew & "'" & _
        " WHERE (((tblbuilding.b_ctrlno)=" & FG_Building.TextMatrix(FG_Building.Row, 10) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_TD = Nothing

Call Get_Name

End Sub

Private Sub Form_Load()

cmb_search.Text = "Name"
Call Get_Null

End Sub

Private Sub Get_Null()

Dim RS_Null As ADODB.Recordset

Set RS_Null = New ADODB.Recordset
RS_Null.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_avalue, tblbuilding.b_mvalue, tblbuilding.b_area, tblbuilding.b_tcode, tblbuilding.b_status, tblbuilding.b_tax, tblbuilding.b_ctrlno" & _
    " FROM tblbuilding LEFT JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblowner.ownr_name) Is Null)) OR (((tblbuilding.b_arp) Is Null)) OR (((tblbuilding.b_tcode) Is Null))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Null.EOF Then
    Set FG_Building.DataSource = RS_Null
    Call Get_Update
Else
    Call Get_Init
End If

Set RS_Null = Nothing

End Sub

Private Sub Get_Init()

FG_Building.Clear
FG_Building.Rows = 2
FG_Building.Cols = 11

FG_Building.ColAlignment(4) = 6
FG_Building.ColAlignment(5) = 6
FG_Building.ColAlignment(6) = 6
'FG_Land.ColAlignment(5) = 3

FG_Building.ColWidth(0) = 200
FG_Building.ColWidth(1) = 1800
FG_Building.ColWidth(2) = 1500
FG_Building.ColWidth(3) = 2500
FG_Building.ColWidth(4) = 1500
FG_Building.ColWidth(5) = 1500
FG_Building.ColWidth(6) = 1500
FG_Building.ColWidth(7) = 1000
FG_Building.ColWidth(8) = 1000
FG_Building.ColWidth(9) = 1000
FG_Building.ColWidth(10) = 800

FG_Building.TextMatrix(0, 1) = "PIN"
FG_Building.TextMatrix(0, 2) = "TD"
FG_Building.TextMatrix(0, 3) = "Owner"
FG_Building.TextMatrix(0, 4) = "A-Value"
FG_Building.TextMatrix(0, 5) = "M-Value"
FG_Building.TextMatrix(0, 6) = "Area"
FG_Building.TextMatrix(0, 7) = "T-Code"
FG_Building.TextMatrix(0, 8) = "Status"
FG_Building.TextMatrix(0, 9) = "Taxable"
FG_Building.TextMatrix(0, 10) = "ID"

End Sub

Private Sub Get_Update()

'FG_Building.Clear
'FG_Building.Rows = 2
'FG_Building.Cols = 11

FG_Building.ColAlignment(4) = 6
FG_Building.ColAlignment(5) = 6
FG_Building.ColAlignment(6) = 6
'FG_Land.ColAlignment(5) = 3

FG_Building.ColWidth(0) = 200
FG_Building.ColWidth(1) = 1800
FG_Building.ColWidth(2) = 1500
FG_Building.ColWidth(3) = 2500
FG_Building.ColWidth(4) = 1500
FG_Building.ColWidth(5) = 1500
FG_Building.ColWidth(6) = 1500
FG_Building.ColWidth(7) = 1000
FG_Building.ColWidth(8) = 1000
FG_Building.ColWidth(9) = 1000
FG_Building.ColWidth(10) = 800

FG_Building.TextMatrix(0, 1) = "PIN"
FG_Building.TextMatrix(0, 2) = "TD"
FG_Building.TextMatrix(0, 3) = "Owner"
FG_Building.TextMatrix(0, 4) = "A-Value"
FG_Building.TextMatrix(0, 5) = "M-Value"
FG_Building.TextMatrix(0, 6) = "Area"
FG_Building.TextMatrix(0, 7) = "T-Code"
FG_Building.TextMatrix(0, 8) = "Status"
FG_Building.TextMatrix(0, 9) = "Taxable"
FG_Building.TextMatrix(0, 10) = "ID"

End Sub

Private Sub Get_Name()

Dim RS_Building As ADODB.Recordset

Set RS_Building = New ADODB.Recordset

Select Case cmb_search.Text
    Case "Name"
        RS_Building.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_avalue, tblbuilding.b_mvalue, tblbuilding.b_area, tblbuilding.b_tcode, tblbuilding.b_status, tblbuilding.b_tax, tblbuilding.b_ctrlno" & _
            " FROM tblbuilding LEFT JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
            " WHERE (((tblowner.ownr_name) Like '" & txt_search.Text & "%'))" & _
            " ORDER BY tblowner.ownr_name", oCon_Svr, adOpenStatic, adLockReadOnly
    Case "TD"
        RS_Building.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_avalue, tblbuilding.b_mvalue, tblbuilding.b_area, tblbuilding.b_tcode, tblbuilding.b_status, tblbuilding.b_tax, tblbuilding.b_ctrlno" & _
            " FROM tblbuilding LEFT JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
            " WHERE (((tblbuilding.b_arp) Like '%" & txt_search.Text & "%'))" & _
            " ORDER BY tblbuilding.b_arp", oCon_Svr, adOpenStatic, adLockReadOnly
    Case "PIN"
        RS_Building.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_avalue, tblbuilding.b_mvalue, tblbuilding.b_area, tblbuilding.b_tcode, tblbuilding.b_status, tblbuilding.b_tax, tblbuilding.b_ctrlno" & _
            " FROM tblbuilding LEFT JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
            " WHERE (((tblbuilding.b_pin) Like '%" & txt_search.Text & "%'))" & _
            " ORDER BY tblbuilding.b_pin", oCon_Svr, adOpenStatic, adLockReadOnly
End Select

If Not RS_Building.EOF Then
    Set FG_Building.DataSource = RS_Building
    Call Get_Update
Else
    Call Get_Init
End If

Set RS_Building = Nothing

End Sub

Private Sub txt_search_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    Call Get_Name
End If

End Sub
