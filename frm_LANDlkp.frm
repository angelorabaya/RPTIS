VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_LANDlkp 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "LAND Lookup"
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
      ItemData        =   "frm_LANDlkp.frx":0000
      Left            =   855
      List            =   "frm_LANDlkp.frx":000D
      TabIndex        =   8
      Top             =   165
      Width           =   1815
   End
   Begin VB.CommandButton cmd_td 
      Caption         =   "Change TD"
      Height          =   405
      Left            =   8790
      TabIndex        =   5
      Top             =   5475
      Width           =   1440
   End
   Begin VB.CommandButton cmd_pin 
      Caption         =   "Change PIN"
      Height          =   405
      Left            =   7350
      TabIndex        =   4
      Top             =   5475
      Width           =   1440
   End
   Begin VB.TextBox txt_search 
      Appearance      =   0  'Flat
      Height          =   345
      Left            =   2700
      TabIndex        =   0
      Top             =   135
      Width           =   3330
   End
   Begin VB.ComboBox cmb_sort 
      Height          =   315
      ItemData        =   "frm_LANDlkp.frx":0020
      Left            =   855
      List            =   "frm_LANDlkp.frx":002A
      TabIndex        =   3
      Top             =   5505
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.CommandButton cmd_sort 
      Caption         =   "Sort Now"
      Height          =   315
      Left            =   2700
      TabIndex        =   2
      Top             =   5505
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.CommandButton cmd_ok 
      Caption         =   "OK"
      Height          =   405
      Left            =   10365
      TabIndex        =   1
      Top             =   5460
      Width           =   1440
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid FG_Land 
      Height          =   4785
      Left            =   225
      TabIndex        =   9
      Top             =   585
      Width           =   11580
      _ExtentX        =   20426
      _ExtentY        =   8440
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
      Left            =   240
      TabIndex        =   7
      Top             =   210
      Width           =   510
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Sort by"
      Height          =   195
      Left            =   240
      TabIndex        =   6
      Top             =   5550
      Visible         =   0   'False
      Width           =   495
   End
End
Attribute VB_Name = "frm_LANDlkp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim lCol As String

Private Sub cmd_ok_Click()

If FG_Land.TextMatrix(1, 1) <> "" Then
    frm_LAND.txt_pin.Text = FG_Land.TextMatrix(FG_Land.Row, 1)
    frm_LAND.txt_arp.Text = FG_Land.TextMatrix(FG_Land.Row, 2)

    Call frm_LAND.txt_arp_LostFocus

    Unload Me
End If

End Sub

Private Sub cmd_pin_Click()

Dim lnew As String
Dim RS_PIN As ADODB.Recordset

lnew = InputBox("Change " & FG_Land.TextMatrix(FG_Land.Row, 1) & " to", "Change PIN")

If lnew <> "" Then
    Set RS_PIN = New ADODB.Recordset
    'RS_PIN.Open "UPDATE tblland SET tblland.lnd_pin = '" & lnew & "'" & _
    '    " WHERE (((tblland.lnd_pin)='" & FG_Land.TextMatrix(FG_Land.Row, 1) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    RS_PIN.Open "UPDATE tblland SET tblland.lnd_pin = '" & lnew & "'" & _
        " WHERE (((tblland.lnd_ctrlno)=" & FG_Land.TextMatrix(FG_Land.Row, 10) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_PIN = Nothing

'Call txt_search_Change
If lCol <> "" Then Call Get_Name

End Sub

Private Sub cmd_sort_Click()

'If cmb_sort.Text = "Descending" Then
'    Call Get_Init(fg_Land.TextMatrix(0, fg_Land.Col), 2)
'Else
'    Call Get_Init(fg_Land.TextMatrix(0, fg_Land.Col), 1)
'End If

End Sub

Private Sub cmd_td_Click()

Dim lnew As String
Dim RS_TD As ADODB.Recordset

lnew = InputBox("Change " & FG_Land.TextMatrix(FG_Land.Row, 3) & " to", "Change TD")

If lnew <> "" Then
    Set RS_TD = New ADODB.Recordset
    RS_TD.Open "UPDATE tblland SET tblland.lnd_arp = '" & lnew & "'" & _
        " WHERE (((lnd_ctrlno)=" & FG_Land.TextMatrix(FG_Land.Row, 10) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_TD = Nothing

'Call txt_search_Change
If lCol <> "" Then Call Get_Name

End Sub

Private Sub FG_Land_Click()

lCol = FG_Land.TextMatrix(0, FG_Land.Col)

End Sub

Private Sub Form_Load()

cmb_search.Text = "Name"
cmb_sort.Text = "Ascending"
Call Get_Null

End Sub

Private Sub Get_Null()

Dim RS_Null As ADODB.Recordset

Set RS_Null = New ADODB.Recordset
RS_Null.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_avalue, tblland.lnd_mvalue, tblland.lnd_area, tblland.lnd_tcode, tblland.lnd_status, tblland.lnd_tax, tblland.lnd_ctrlno" & _
    " FROM tblland LEFT JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    " Where (((tblowner.ownr_name) Is Null)) Or (((tblland.lnd_arp) Is Null)) Or (((tblland.lnd_pin) Is Null)) Or (((tblland.lnd_tcode) Is Null)) Or (((tblland.lnd_avalue) <= 0))" & _
    " ORDER BY tblland.lnd_pin", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Null.EOF Then
    Set FG_Land.DataSource = RS_Null
    Call Get_Update
Else
    Call Get_Init
End If

Set RS_Null = Nothing

End Sub

Private Sub Get_Init()

FG_Land.Clear
FG_Land.Rows = 2
FG_Land.Cols = 11

FG_Land.ColAlignment(4) = 6
FG_Land.ColAlignment(5) = 6
FG_Land.ColAlignment(6) = 6
'FG_Land.ColAlignment(5) = 3

FG_Land.ColWidth(0) = 200
FG_Land.ColWidth(1) = 1800
FG_Land.ColWidth(2) = 1500
FG_Land.ColWidth(3) = 2500
FG_Land.ColWidth(4) = 1500
FG_Land.ColWidth(5) = 1500
FG_Land.ColWidth(6) = 1500
FG_Land.ColWidth(7) = 1000
FG_Land.ColWidth(8) = 1000
FG_Land.ColWidth(9) = 1000
FG_Land.ColWidth(10) = 800

FG_Land.TextMatrix(0, 1) = "PIN"
FG_Land.TextMatrix(0, 2) = "TD"
FG_Land.TextMatrix(0, 3) = "Owner"
FG_Land.TextMatrix(0, 4) = "A-Value"
FG_Land.TextMatrix(0, 5) = "M-Value"
FG_Land.TextMatrix(0, 6) = "Area"
FG_Land.TextMatrix(0, 7) = "T-Code"
FG_Land.TextMatrix(0, 8) = "Status"
FG_Land.TextMatrix(0, 9) = "Taxable"
FG_Land.TextMatrix(0, 10) = "ID"

End Sub

Private Sub Get_Update()

'fg_Land.Clear
'fg_Land.Rows = 2
'fg_Land.Cols = 11

FG_Land.ColAlignment(4) = 6
FG_Land.ColAlignment(5) = 6
FG_Land.ColAlignment(6) = 6
'FG_Land.ColAlignment(5) = 3

FG_Land.ColWidth(0) = 200
FG_Land.ColWidth(1) = 1800
FG_Land.ColWidth(2) = 1500
FG_Land.ColWidth(3) = 2500
FG_Land.ColWidth(4) = 1500
FG_Land.ColWidth(5) = 1500
FG_Land.ColWidth(6) = 1500
FG_Land.ColWidth(7) = 1000
FG_Land.ColWidth(8) = 1000
FG_Land.ColWidth(9) = 1000
FG_Land.ColWidth(10) = 800

FG_Land.TextMatrix(0, 1) = "PIN"
FG_Land.TextMatrix(0, 2) = "TD"
FG_Land.TextMatrix(0, 3) = "Owner"
FG_Land.TextMatrix(0, 4) = "A-Value"
FG_Land.TextMatrix(0, 5) = "M-Value"
FG_Land.TextMatrix(0, 6) = "Area"
FG_Land.TextMatrix(0, 7) = "T-Code"
FG_Land.TextMatrix(0, 8) = "Status"
FG_Land.TextMatrix(0, 9) = "Taxable"
FG_Land.TextMatrix(0, 10) = "ID"

End Sub

Private Sub Get_Name()

Dim RS_Land As ADODB.Recordset

Set RS_Land = New ADODB.Recordset

Select Case cmb_search.Text
    Case "Name"
        RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_avalue, tblland.lnd_mvalue, tblland.lnd_area, tblland.lnd_tcode, tblland.lnd_status, tblland.lnd_tax, tblland.lnd_ctrlno" & _
            " FROM tblland LEFT JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
            " WHERE (((tblowner.ownr_name) Like '" & txt_search.Text & "%'))" & _
            " ORDER BY tblowner.ownr_name", oCon_Svr, adOpenStatic, adLockReadOnly
        
    Case "TD"
        RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_avalue, tblland.lnd_mvalue, tblland.lnd_area, tblland.lnd_tcode, tblland.lnd_status, tblland.lnd_tax, tblland.lnd_ctrlno" & _
            " FROM tblland LEFT JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
            " WHERE (((tblland.lnd_arp) Like '%" & txt_search.Text & "%'))" & _
            " ORDER BY tblland.lnd_arp", oCon_Svr, adOpenStatic, adLockReadOnly
        
    Case "PIN"
        RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_avalue, tblland.lnd_mvalue, tblland.lnd_area, tblland.lnd_tcode, tblland.lnd_status, tblland.lnd_tax, tblland.lnd_ctrlno" & _
            " FROM tblland LEFT JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
            " WHERE (((tblland.lnd_pin) Like '%" & txt_search.Text & "%'))" & _
            " ORDER BY tblland.lnd_pin", oCon_Svr, adOpenStatic, adLockReadOnly
End Select

If Not RS_Land.EOF Then
    Set FG_Land.DataSource = RS_Land
    Call Get_Update
Else
    Call Get_Init
End If

Set RS_Land = Nothing

End Sub

Private Sub txt_search_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    Call Get_Name
End If

End Sub
