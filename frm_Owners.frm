VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_Owners 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Property Owners"
   ClientHeight    =   3135
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3135
   ScaleWidth      =   10710
   StartUpPosition =   2  'CenterScreen
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_test 
      Height          =   225
      Left            =   3225
      TabIndex        =   21
      Top             =   975
      Visible         =   0   'False
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   397
      _Version        =   393216
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.TextBox txt_search 
      Height          =   330
      Left            =   5100
      TabIndex        =   0
      Top             =   165
      Width           =   5445
   End
   Begin VB.CommandButton cmd_dep 
      Caption         =   "&Check Dependencies"
      Height          =   255
      Left            =   6495
      TabIndex        =   20
      Top             =   2685
      Width           =   1710
   End
   Begin VB.CommandButton cmd_select 
      Caption         =   "&Select"
      Height          =   255
      Left            =   8205
      TabIndex        =   1
      Top             =   2685
      Width           =   1170
   End
   Begin VB.CommandButton cmd_delete 
      Caption         =   "&Delete"
      Height          =   255
      Left            =   9375
      TabIndex        =   2
      Top             =   2685
      Width           =   1170
   End
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   645
      Left            =   3060
      TabIndex        =   11
      Top             =   2040
      Width           =   1215
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid dg_owners 
      Height          =   2115
      Left            =   4365
      TabIndex        =   3
      Top             =   570
      Width           =   6180
      _ExtentX        =   10901
      _ExtentY        =   3731
      _Version        =   393216
      AllowBigSelection=   0   'False
      FocusRect       =   2
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Search"
      Height          =   195
      Left            =   4395
      TabIndex        =   19
      Top             =   240
      Width           =   510
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "C-Name"
      Height          =   195
      Left            =   195
      TabIndex        =   18
      Top             =   1365
      Width           =   570
   End
   Begin MSForms.TextBox txt_cname 
      Height          =   315
      Left            =   1065
      TabIndex        =   7
      Top             =   1305
      Width           =   3225
      VariousPropertyBits=   751847451
      Size            =   "5689;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "M.I."
      Height          =   195
      Left            =   195
      TabIndex        =   17
      Top             =   1020
      Width           =   270
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "First Name"
      Height          =   195
      Left            =   195
      TabIndex        =   16
      Top             =   600
      Width           =   750
   End
   Begin MSForms.TextBox txt_mi 
      Height          =   315
      Left            =   1065
      TabIndex        =   6
      Top             =   930
      Width           =   690
      VariousPropertyBits=   751847451
      Size            =   "1217;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_fname 
      Height          =   315
      Left            =   1065
      TabIndex        =   5
      Top             =   570
      Width           =   3225
      VariousPropertyBits=   751847451
      Size            =   "5689;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_telno 
      Height          =   315
      Left            =   1065
      TabIndex        =   10
      Top             =   2370
      Width           =   1920
      VariousPropertyBits=   751847451
      Size            =   "3387;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_tin 
      Height          =   315
      Left            =   1065
      TabIndex        =   9
      Top             =   2010
      Width           =   1920
      VariousPropertyBits=   751847451
      Size            =   "3387;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_address 
      Height          =   315
      Left            =   1065
      TabIndex        =   8
      Top             =   1665
      Width           =   3225
      VariousPropertyBits=   751847451
      Size            =   "5689;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_lname 
      Height          =   315
      Left            =   1065
      TabIndex        =   4
      Top             =   195
      Width           =   3225
      VariousPropertyBits=   751847451
      Size            =   "5689;556"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Tel. No."
      Height          =   195
      Left            =   195
      TabIndex        =   15
      Top             =   2430
      Width           =   570
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "TIN"
      Height          =   195
      Left            =   195
      TabIndex        =   14
      Top             =   2085
      Width           =   270
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Address"
      Height          =   195
      Left            =   195
      TabIndex        =   13
      Top             =   1695
      Width           =   570
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Last Name"
      Height          =   195
      Left            =   195
      TabIndex        =   12
      Top             =   225
      Width           =   765
   End
End
Attribute VB_Name = "frm_Owners"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public pOwner As String

Private Sub cmd_add_Click()

Dim RS_Ownr As ADODB.Recordset

On Error Resume Next

If cmd_add.Caption = "Add" Then
    If txt_cname.Text <> "" Then
        Set RS_Ownr = New ADODB.Recordset
        RS_Ownr.Open "SELECT * From tblowner WHERE (((tblowner.ownr_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

        RS_Ownr.AddNew
    End If
Else
    If txt_cname.Text <> "" Then
        Set RS_Ownr = New ADODB.Recordset
        RS_Ownr.Open "SELECT * From tblowner WHERE (((tblowner.ownr_ctrlno)=" & dg_owners.TextMatrix(dg_owners.Row, 5) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    End If
End If

If txt_cname.Text <> "" Then
    RS_Ownr("ownr_name") = txt_cname.Text
    RS_Ownr("ownr_address") = txt_address.Text
    RS_Ownr("ownr_tin") = txt_tin.Text
    RS_Ownr("ownr_telno") = txt_telno.Text
    RS_Ownr.Update
End If

Set RS_Ownr = Nothing

'Select Case pOwnerLkp
'    Case 1
        'frm_LAND.cmb_owners.Text = txt_cname.Text
'        pn_Owner = txt_cname.Text
'        Unload Me
'    Case 2
'        pn_Owner = txt_cname.Text
'        Unload Me
'End Select

If pOwner = "L" And cmd_add.Caption = "Add" Then
    frm_LAND.cmb_owners = txt_cname.Text
    frm_LAND.txt_address = txt_address.Text
    frm_LAND.txt_tin = txt_tin.Text
    frm_LAND.txt_telno = txt_telno.Text
    'frm_LAND.txt_spowner = dg_owners.TextMatrix(dg_owners.Row, 1)
    Unload Me
End If

If pOwner = "B" And cmd_add.Caption = "Add" Then
    frm_BUILDING.cmb_owners = txt_cname.Text
    frm_BUILDING.txt_address = txt_address.Text
    frm_BUILDING.txt_tin = txt_tin.Text
    frm_BUILDING.txt_telno = txt_telno.Text
    'frm_BUILDING.txt_spowner = dg_owners.TextMatrix(dg_owners.Row, 1)
    Unload Me
End If

If pOwner = "M" And cmd_add.Caption = "Add" Then
    frm_MACHINERY.cmb_owners = txt_cname.Text
    frm_MACHINERY.txt_address = txt_address.Text
    frm_MACHINERY.txt_tin = txt_tin.Text
    frm_MACHINERY.txt_telno = txt_telno.Text
    Unload Me
End If

Call Get_OwnersFind
Call Clear_Fields

End Sub

Private Sub Clear_Fields()

txt_lname.Enabled = True
txt_fname.Enabled = True
txt_mi.Enabled = True

cmd_add.Caption = "Add"
txt_lname.Text = ""
txt_fname.Text = ""
txt_mi.Text = ""
txt_cname.Text = ""
txt_address.Text = ""
txt_tin.Text = ""
txt_telno.Text = ""
txt_lname.SetFocus

End Sub

Private Sub cmd_add_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)

If Button = 2 Then
    Call Clear_Fields
End If

End Sub

Private Sub cmd_delete_Click()

Dim RS_Owners As ADODB.Recordset
Dim ans As Long

ans = MsgBox("Delete selected record?", vbCritical + vbYesNo, "Warning!")

If ans = 6 Then
    Set RS_Owners = New ADODB.Recordset
    RS_Owners.Open "DELETE FROM tblowner" & _
        " WHERE (((tblowner.ownr_ctrlno)=" & dg_owners.TextMatrix(dg_owners.Row, 5) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
End If

Set RS_Owners = Nothing

Call Clear_Fields
Call Get_OwnersFind

End Sub

Private Sub cmd_dep_Click()
    frm_Dependencies.pCtrlno = dg_owners.TextMatrix(dg_owners.Row, 5)
    frm_Dependencies.Show 1, Me
End Sub

Private Sub cmd_select_Click()

If pOwner = "L" Then
    frm_LAND.cmb_owners = dg_owners.TextMatrix(dg_owners.Row, 1)
    frm_LAND.txt_address = dg_owners.TextMatrix(dg_owners.Row, 2)
    frm_LAND.txt_tin = dg_owners.TextMatrix(dg_owners.Row, 3)
    frm_LAND.txt_telno = dg_owners.TextMatrix(dg_owners.Row, 4)
    'frm_LAND.txt_spowner = dg_owners.TextMatrix(dg_owners.Row, 1)
    Unload Me
    frm_LAND.cmb_owners.SetFocus
End If

If pOwner = "B" Then
    frm_BUILDING.cmb_owners = dg_owners.TextMatrix(dg_owners.Row, 1)
    frm_BUILDING.txt_address = dg_owners.TextMatrix(dg_owners.Row, 2)
    frm_BUILDING.txt_tin = dg_owners.TextMatrix(dg_owners.Row, 3)
    frm_BUILDING.txt_telno = dg_owners.TextMatrix(dg_owners.Row, 4)
    'frm_BUILDING.txt_spowner = dg_owners.TextMatrix(dg_owners.Row, 1)
    Unload Me
    frm_BUILDING.cmb_owners.SetFocus
End If

If pOwner = "M" Then
    frm_MACHINERY.cmb_owners = dg_owners.TextMatrix(dg_owners.Row, 1)
    frm_MACHINERY.txt_address = dg_owners.TextMatrix(dg_owners.Row, 2)
    frm_MACHINERY.txt_tin = dg_owners.TextMatrix(dg_owners.Row, 3)
    frm_MACHINERY.txt_telno = dg_owners.TextMatrix(dg_owners.Row, 4)
    'frm_MACHINERY.txt_spowner = dg_owners.TextMatrix(dg_owners.Row, 1)
    Unload Me
    frm_MACHINERY.cmb_owners.SetFocus
End If

End Sub

Private Sub dg_owners_Click()

If dg_owners.TextMatrix(dg_owners.Row, 1) <> "" Then
    txt_lname.Enabled = False
    txt_fname.Enabled = False
    txt_mi.Enabled = False
    
    txt_cname.Text = dg_owners.TextMatrix(dg_owners.Row, 1)
    txt_address.Text = dg_owners.TextMatrix(dg_owners.Row, 2)
    txt_tin.Text = dg_owners.TextMatrix(dg_owners.Row, 3)
    txt_telno.Text = dg_owners.TextMatrix(dg_owners.Row, 4)
    
    cmd_add.Caption = "Update"
    txt_cname.SetFocus
End If

End Sub

Private Sub Form_Load()

'Call Get_Owners

'Set dg_owners.DataSource = Nothing
'dg_owners.Clear
'dg_owners.Rows = 2
'dg_owners.Cols = 6

Call Get_Init

End Sub

Private Sub Get_Init()

dg_owners.Clear
dg_owners.Rows = 2
dg_owners.Cols = 6

dg_owners.ColWidth(0) = 200
dg_owners.ColWidth(1) = 2000
dg_owners.ColWidth(2) = 2000
dg_owners.ColWidth(3) = 1000
dg_owners.ColWidth(4) = 1000
dg_owners.ColWidth(5) = 700

dg_owners.TextMatrix(0, 1) = "Name"
dg_owners.TextMatrix(0, 2) = "Address"
dg_owners.TextMatrix(0, 3) = "TIN"
dg_owners.TextMatrix(0, 4) = "Tel. No."
dg_owners.TextMatrix(0, 5) = "ID"

End Sub

Private Sub Get_Update()

dg_owners.ColWidth(0) = 200
dg_owners.ColWidth(1) = 2000
dg_owners.ColWidth(2) = 2000
dg_owners.ColWidth(3) = 1000
dg_owners.ColWidth(4) = 1000
dg_owners.ColWidth(5) = 700

dg_owners.TextMatrix(0, 1) = "Name"
dg_owners.TextMatrix(0, 2) = "Address"
dg_owners.TextMatrix(0, 3) = "TIN"
dg_owners.TextMatrix(0, 4) = "Tel. No."
dg_owners.TextMatrix(0, 5) = "ID"

End Sub

Private Sub Get_Owners()

Dim RS_Owners As ADODB.Recordset

Set RS_Owners = New ADODB.Recordset
RS_Owners.Open "SELECT tblowner.ownr_name, tblowner.ownr_address, tblowner.ownr_tin, tblowner.ownr_telno, tblowner.ownr_ctrlno" & _
    " From tblowner" & _
    " ORDER BY tblowner.ownr_name", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Owners.EOF Then
    Set dg_owners.DataSource = RS_Owners
    Call Get_Update
Else
    Call Get_Init
End If

Set RS_Owners = Nothing

End Sub

Private Sub Get_OwnersFind()

Dim RS_Owners As ADODB.Recordset

Set RS_Owners = New ADODB.Recordset
RS_Owners.Open "SELECT tblowner.ownr_name, tblowner.ownr_address, tblowner.ownr_tin, tblowner.ownr_telno, tblowner.ownr_ctrlno" & _
    " From tblowner" & _
    " WHERE (((tblowner.ownr_name) Like '%" & txt_search.Text & "%'))" & _
    " ORDER BY tblowner.ownr_name", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Owners.EOF Then
    Set dg_owners.DataSource = RS_Owners
    Call Get_Update
Else
    Call Get_Init
End If

Set RS_Owners = Nothing

End Sub

Private Sub Form_Unload(Cancel As Integer)
pOwnerLkp = 0
End Sub

Private Sub txt_address_Change()
    txt_address.Text = StrConv(txt_address.Text, vbProperCase)
End Sub

Private Sub txt_fname_Change()
    txt_fname.Text = StrConv(txt_fname.Text, vbProperCase)
    txt_cname.Text = txt_lname.Text & ", " & txt_fname.Text & " " & IIf(Left(txt_mi.Text, 1) <> "", Left(txt_mi.Text & ".", 1), "")
End Sub

Private Sub txt_lname_Change()
    txt_lname.Text = StrConv(txt_lname.Text, vbProperCase)
    txt_cname.Text = txt_lname.Text & ", " & txt_fname.Text & " " & IIf(Left(txt_mi.Text, 1) <> "", Left(txt_mi.Text & ".", 1), "")
End Sub

Private Sub txt_mi_Change()
    'txt_mi.Text = UCase(txt_mi.Text)
    txt_cname.Text = txt_lname.Text & ", " & txt_fname.Text & " " & Left(txt_mi.Text, 1) & "."
End Sub

Private Sub txt_search_Change()
    Call Get_Init
End Sub

Private Sub txt_search_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    If txt_search.Text = "" Then
        Call Get_Owners
    Else
        Call Get_OwnersFind
    End If
End If

End Sub
