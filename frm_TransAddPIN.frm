VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_TransAddPIN 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Add PIN"
   ClientHeight    =   6060
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7920
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6060
   ScaleWidth      =   7920
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txt_td 
      Height          =   330
      Left            =   720
      TabIndex        =   0
      Top             =   180
      Width           =   2595
   End
   Begin VB.CommandButton cmd_td 
      Caption         =   "Find"
      Height          =   315
      Left            =   3330
      TabIndex        =   13
      Top             =   180
      Width           =   600
   End
   Begin VB.CommandButton cmd_sname 
      Caption         =   "Select"
      Height          =   240
      Left            =   6465
      TabIndex        =   12
      Top             =   5610
      Width           =   1245
   End
   Begin VB.CommandButton cmd_nameselect 
      Caption         =   "Check Property"
      Height          =   240
      Left            =   6465
      TabIndex        =   10
      Top             =   3990
      Width           =   1245
   End
   Begin VB.CommandButton cmd_spin 
      Caption         =   "Select"
      Height          =   240
      Left            =   6465
      TabIndex        =   8
      Top             =   1965
      Width           =   1245
   End
   Begin VB.CommandButton cmd_name 
      Caption         =   "Find"
      Height          =   330
      Left            =   3330
      TabIndex        =   7
      Top             =   2190
      Width           =   600
   End
   Begin VB.TextBox txt_name 
      Height          =   330
      Left            =   720
      TabIndex        =   1
      Top             =   2190
      Width           =   2595
   End
   Begin VB.CommandButton cmd_pin 
      Caption         =   "Find"
      Height          =   315
      Left            =   7095
      TabIndex        =   4
      Top             =   2235
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.TextBox txt_pin 
      Height          =   330
      Left            =   4485
      TabIndex        =   3
      Top             =   2235
      Visible         =   0   'False
      Width           =   2595
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_pin 
      Height          =   1335
      Left            =   210
      TabIndex        =   5
      Top             =   630
      Width           =   7485
      _ExtentX        =   13203
      _ExtentY        =   2355
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_name 
      Height          =   1335
      Left            =   225
      TabIndex        =   9
      Top             =   2655
      Width           =   7485
      _ExtentX        =   13203
      _ExtentY        =   2355
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_namegrid 
      Height          =   1335
      Left            =   225
      TabIndex        =   11
      Top             =   4275
      Width           =   7485
      _ExtentX        =   13203
      _ExtentY        =   2355
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label lbl_location 
      Alignment       =   1  'Right Justify
      Height          =   330
      Left            =   4050
      TabIndex        =   15
      Top             =   180
      Visible         =   0   'False
      Width           =   3645
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "TD"
      Height          =   195
      Left            =   255
      TabIndex        =   14
      Top             =   255
      Width           =   225
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Name"
      Height          =   195
      Left            =   225
      TabIndex        =   6
      Top             =   2235
      Width           =   420
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "PIN"
      Height          =   195
      Left            =   4020
      TabIndex        =   2
      Top             =   2310
      Visible         =   0   'False
      Width           =   270
   End
End
Attribute VB_Name = "frm_TransAddPIN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_name_Click()

Dim RS_Owner As ADODB.Recordset

txt_pin.Text = ""
txt_td.Text = ""
fg_name.Clear
Call Get_Init

Set RS_Owner = New ADODB.Recordset
RS_Owner.Open "SELECT tblowner.ownr_name, tblowner.ownr_address, tblowner.ownr_ctrlno" & _
    " From tblowner" & _
    " WHERE (((tblowner.ownr_name) Like '" & txt_name.Text & "%'))" & _
    " ORDER BY tblowner.ownr_name", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Owner.EOF

    If fg_name.TextMatrix(1, 1) <> "" Then
        fg_name.AddItem ""
        fg_name.TextMatrix(fg_name.Rows - 1, 1) = RS_Owner("ownr_name")
        fg_name.TextMatrix(fg_name.Rows - 1, 2) = RS_Owner("ownr_address")
        fg_name.TextMatrix(fg_name.Rows - 1, 3) = RS_Owner("ownr_ctrlno")
    Else
        fg_name.TextMatrix(1, 1) = RS_Owner("ownr_name")
        fg_name.TextMatrix(1, 2) = RS_Owner("ownr_address")
        fg_name.TextMatrix(1, 3) = RS_Owner("ownr_ctrlno")
    End If

    RS_Owner.MoveNext
Loop

Set RS_Owner = Nothing

End Sub

Private Sub cmd_nameselect_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_Building As ADODB.Recordset
Dim RS_Machinery As ADODB.Recordset

'On Error Resume Next

fg_namegrid.Clear
fg_namegrid.Cols = 5
fg_namegrid.Rows = 2

'populate name grid 2
fg_namegrid.ColWidth(0) = 200
fg_namegrid.ColWidth(1) = 1000
fg_namegrid.ColWidth(2) = 2000
fg_namegrid.ColWidth(3) = 1700
fg_namegrid.ColWidth(4) = 2500

fg_namegrid.TextMatrix(0, 1) = "Category"
fg_namegrid.TextMatrix(0, 2) = "PIN"
fg_namegrid.TextMatrix(0, 3) = "TD"
fg_namegrid.TextMatrix(0, 4) = "Owner"

If fg_name.TextMatrix(1, 1) <> "" Then

'get land properties
Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_status" & _
    " FROM tblland INNER JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    " Where (((tblland.lnd_ownerid) = " & fg_name.TextMatrix(fg_name.Row, 3) & "))" & _
    " ORDER BY tblland.lnd_pin, tblland.lnd_arp", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Land.EOF

    If fg_namegrid.TextMatrix(1, 1) <> "" Then
        fg_namegrid.AddItem ""
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 1) = "Land"
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 2) = RS_Land("lnd_pin")
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 3) = RS_Land("lnd_arp")
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 4) = RS_Land("ownr_name")
    Else
        fg_namegrid.TextMatrix(1, 1) = "Land"
        fg_namegrid.TextMatrix(1, 2) = RS_Land("lnd_pin")
        fg_namegrid.TextMatrix(1, 3) = RS_Land("lnd_arp")
        fg_namegrid.TextMatrix(1, 4) = RS_Land("ownr_name")
    End If

    RS_Land.MoveNext
Loop

'get building properties
Set RS_Building = New ADODB.Recordset
RS_Building.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_status, tblbuilding.b_ownerid" & _
    " FROM tblbuilding INNER JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
    " Where (((tblbuilding.b_ownerid) = " & fg_name.TextMatrix(fg_name.Row, 3) & "))" & _
    " ORDER BY tblbuilding.b_pin, tblbuilding.b_arp", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Building.EOF

    If fg_namegrid.TextMatrix(1, 1) <> "" Then
        fg_namegrid.AddItem ""
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 1) = "Building"
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 2) = RS_Building("b_pin")
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 3) = RS_Building("b_arp")
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 4) = RS_Building("ownr_name")
    Else
        fg_namegrid.TextMatrix(1, 1) = "Building"
        fg_namegrid.TextMatrix(1, 2) = RS_Building("b_pin")
        fg_namegrid.TextMatrix(1, 3) = RS_Building("b_arp")
        fg_namegrid.TextMatrix(1, 4) = RS_Building("ownr_name")
    End If

    RS_Building.MoveNext
Loop

'get machinery properties
Set RS_Machinery = New ADODB.Recordset
RS_Machinery.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_status" & _
    " From tblmachinery" & _
    " WHERE (((tblmachinery.m_owner)='" & fg_name.TextMatrix(fg_name.Row, 1) & "'))" & _
    " ORDER BY tblmachinery.m_pin, tblmachinery.m_arp", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Machinery.EOF
    
    If fg_namegrid.TextMatrix(1, 1) <> "" Then
        fg_namegrid.AddItem ""
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 1) = "Machinery"
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 2) = RS_Machinery("m_pin")
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 3) = RS_Machinery("m_arp")
        fg_namegrid.TextMatrix(fg_namegrid.Rows - 1, 4) = RS_Machinery("m_owner")
    Else
        fg_namegrid.TextMatrix(1, 1) = "Machinery"
        fg_namegrid.TextMatrix(1, 2) = RS_Machinery("m_pin")
        fg_namegrid.TextMatrix(1, 3) = RS_Machinery("m_arp")
        fg_namegrid.TextMatrix(1, 4) = RS_Machinery("m_owner")
    End If

    RS_Machinery.MoveNext
Loop

End If

Set RS_Land = Nothing
Set RS_Building = Nothing
Set RS_Machinery = Nothing

End Sub

Private Sub cmd_pin_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_Building As ADODB.Recordset
Dim RS_Machinery As ADODB.Recordset

txt_td.Text = ""
txt_name.Text = ""
fg_pin.Clear
fg_name.Clear
fg_namegrid.Clear
Call Get_Init

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_status, tblland.lnd_north, tblland.lnd_east, tblland.lnd_south, tblland.lnd_west" & _
    " FROM tblland INNER JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblland.lnd_pin)='" & txt_pin.Text & "'))" & _
    " ORDER BY tblland.lnd_pin, tblland.lnd_arp", oCon_Svr, adOpenStatic, adLockReadOnly

If RS_Land.EOF Then
    Set RS_Building = New ADODB.Recordset
    RS_Building.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_status" & _
        " FROM tblbuilding INNER JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
        " WHERE (((tblbuilding.b_pin)='" & txt_pin.Text & "'))" & _
        " ORDER BY tblbuilding.b_pin, tblbuilding.b_arp", oCon_Svr, adOpenStatic, adLockReadOnly
    
    If RS_Building.EOF Then
        Set RS_Machinery = New ADODB.Recordset
        RS_Machinery.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_status" & _
            " From tblmachinery" & _
            " WHERE (((tblmachinery.m_pin)='" & txt_pin.Text & "'))" & _
            " ORDER BY tblmachinery.m_pin, tblmachinery.m_arp", oCon_Svr, adOpenStatic, adLockReadOnly
        
        Call Get_LocationM
        
        Do While Not RS_Machinery.EOF
            
            If fg_pin.TextMatrix(1, 1) <> "" Then
                fg_pin.AddItem ""
                fg_pin.TextMatrix(fg_pin.Rows - 1, 1) = "Machinery"
                fg_pin.TextMatrix(fg_pin.Rows - 1, 2) = RS_Machinery("m_pin")
                fg_pin.TextMatrix(fg_pin.Rows - 1, 3) = RS_Machinery("m_arp")
                fg_pin.TextMatrix(fg_pin.Rows - 1, 4) = RS_Machinery("m_owner")
            Else
                fg_pin.TextMatrix(1, 1) = "Machinery"
                fg_pin.TextMatrix(1, 2) = RS_Machinery("m_pin")
                fg_pin.TextMatrix(1, 3) = RS_Machinery("m_arp")
                fg_pin.TextMatrix(1, 4) = RS_Machinery("m_owner")
            End If
        
            RS_Machinery.MoveNext
        Loop
    Else
        Call Get_LocationB
        
        Do While Not RS_Building.EOF
        
            If fg_pin.TextMatrix(1, 1) <> "" Then
                fg_pin.AddItem ""
                fg_pin.TextMatrix(fg_pin.Rows - 1, 1) = "Building"
                fg_pin.TextMatrix(fg_pin.Rows - 1, 2) = RS_Building("b_pin")
                fg_pin.TextMatrix(fg_pin.Rows - 1, 3) = RS_Building("b_arp")
                fg_pin.TextMatrix(fg_pin.Rows - 1, 4) = RS_Building("ownr_name")
            Else
                fg_pin.TextMatrix(1, 1) = "Building"
                fg_pin.TextMatrix(1, 2) = RS_Building("b_pin")
                fg_pin.TextMatrix(1, 3) = RS_Building("b_arp")
                fg_pin.TextMatrix(1, 4) = RS_Building("ownr_name")
            End If
    
            RS_Building.MoveNext
        Loop
    End If
Else
    Call Get_Location
    
    Do While Not RS_Land.EOF

        If fg_pin.TextMatrix(1, 1) <> "" Then
            fg_pin.AddItem ""
            fg_pin.TextMatrix(fg_pin.Rows - 1, 1) = "Land"
            fg_pin.TextMatrix(fg_pin.Rows - 1, 2) = RS_Land("lnd_pin")
            fg_pin.TextMatrix(fg_pin.Rows - 1, 3) = RS_Land("lnd_arp")
            fg_pin.TextMatrix(fg_pin.Rows - 1, 4) = RS_Land("ownr_name")
        Else
            fg_pin.TextMatrix(1, 1) = "Land"
            fg_pin.TextMatrix(1, 2) = RS_Land("lnd_pin")
            fg_pin.TextMatrix(1, 3) = RS_Land("lnd_arp")
            fg_pin.TextMatrix(1, 4) = RS_Land("ownr_name")
        End If

        RS_Land.MoveNext
    Loop
End If

Set RS_Land = Nothing
Set RS_Building = Nothing
Set RS_Machinery = Nothing

End Sub

Private Sub Get_Location()

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(txt_pin.Text, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(txt_pin.Text, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(txt_pin.Text, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    lbl_location.Caption = RS_Loc("brgy_desc") & " " & RS_Loc("mun_desc") & " " & RS_Loc("prov_desc")
Else
    lbl_location.Caption = "Invalid"
End If

End Sub

Private Sub Get_LocationB()

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(txt_pin.Text, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(txt_pin.Text, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(txt_pin.Text, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    lbl_location.Caption = RS_Loc("brgy_desc") & " " & RS_Loc("mun_desc") & " " & RS_Loc("prov_desc")
Else
    lbl_location.Caption = "Invalid"
End If

End Sub

Private Sub Get_LocationM()

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(txt_pin.Text, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(txt_pin.Text, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(txt_pin.Text, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    lbl_location.Caption = RS_Loc("brgy_desc") & " " & RS_Loc("mun_desc") & " " & RS_Loc("prov_desc")
Else
    lbl_location.Caption = "Invalid"
End If

End Sub

Private Sub cmd_sname_Click()

If Is_Duplicate(fg_namegrid.TextMatrix(fg_namegrid.Row, 2), fg_namegrid.TextMatrix(fg_namegrid.Row, 3)) = False Then
    If frm_TransSub.fg_old.TextMatrix(1, 1) <> "" Then
        frm_TransSub.fg_old.AddItem ""
        frm_TransSub.fg_old.TextMatrix(frm_TransSub.fg_old.Rows - 1, 1) = fg_namegrid.TextMatrix(fg_namegrid.Row, 1)
        frm_TransSub.fg_old.TextMatrix(frm_TransSub.fg_old.Rows - 1, 2) = fg_namegrid.TextMatrix(fg_namegrid.Row, 2)
        frm_TransSub.fg_old.TextMatrix(frm_TransSub.fg_old.Rows - 1, 3) = fg_namegrid.TextMatrix(fg_namegrid.Row, 3)
        frm_TransSub.fg_old.TextMatrix(frm_TransSub.fg_old.Rows - 1, 4) = fg_namegrid.TextMatrix(fg_namegrid.Row, 4)
    Else
        frm_TransSub.fg_old.TextMatrix(1, 1) = fg_namegrid.TextMatrix(fg_namegrid.Row, 1)
        frm_TransSub.fg_old.TextMatrix(1, 2) = fg_namegrid.TextMatrix(fg_namegrid.Row, 2)
        frm_TransSub.fg_old.TextMatrix(1, 3) = fg_namegrid.TextMatrix(fg_namegrid.Row, 3)
        frm_TransSub.fg_old.TextMatrix(1, 4) = fg_namegrid.TextMatrix(fg_namegrid.Row, 4)
    End If
    Unload Me
End If

End Sub

Private Function Is_Duplicate(pPin As String, ptd As String) As Boolean

Dim i As Long

Is_Duplicate = False

For i = 1 To (frm_TransSub.fg_old.Rows - 1)
    If frm_TransSub.fg_old.TextMatrix(i, 2) = pPin And frm_TransSub.fg_old.TextMatrix(i, 3) = ptd Then
        Is_Duplicate = True
        Exit For
    End If
Next

End Function

Private Sub cmd_spin_Click()

If Is_Duplicate(fg_pin.TextMatrix(fg_pin.Row, 2), fg_pin.TextMatrix(fg_pin.Row, 3)) = False Then
    If frm_TransSub.fg_old.TextMatrix(1, 1) <> "" Then
        frm_TransSub.fg_old.AddItem ""
        frm_TransSub.fg_old.TextMatrix(frm_TransSub.fg_old.Rows - 1, 1) = fg_pin.TextMatrix(fg_pin.Row, 1)
        frm_TransSub.fg_old.TextMatrix(frm_TransSub.fg_old.Rows - 1, 2) = fg_pin.TextMatrix(fg_pin.Row, 2)
        frm_TransSub.fg_old.TextMatrix(frm_TransSub.fg_old.Rows - 1, 3) = fg_pin.TextMatrix(fg_pin.Row, 3)
        frm_TransSub.fg_old.TextMatrix(frm_TransSub.fg_old.Rows - 1, 4) = fg_pin.TextMatrix(fg_pin.Row, 4)
    Else
        frm_TransSub.fg_old.TextMatrix(1, 1) = fg_pin.TextMatrix(fg_pin.Row, 1)
        frm_TransSub.fg_old.TextMatrix(1, 2) = fg_pin.TextMatrix(fg_pin.Row, 2)
        frm_TransSub.fg_old.TextMatrix(1, 3) = fg_pin.TextMatrix(fg_pin.Row, 3)
        frm_TransSub.fg_old.TextMatrix(1, 4) = fg_pin.TextMatrix(fg_pin.Row, 4)
    End If
    Unload Me
End If

End Sub

Private Sub cmd_td_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_Building As ADODB.Recordset
Dim RS_Machinery As ADODB.Recordset

txt_pin.Text = ""
txt_name.Text = ""
fg_pin.Clear
fg_name.Clear
fg_namegrid.Clear
Call Get_Init

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_status, tblland.lnd_north, tblland.lnd_east, tblland.lnd_south, tblland.lnd_west" & _
    " FROM tblland INNER JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblland.lnd_arp)='" & txt_td.Text & "'))" & _
    " ORDER BY tblland.lnd_pin, tblland.lnd_arp", oCon_Svr, adOpenStatic, adLockReadOnly

If RS_Land.EOF Then
    Set RS_Building = New ADODB.Recordset
    RS_Building.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_status" & _
        " FROM tblbuilding INNER JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
        " WHERE (((tblbuilding.b_arp)='" & txt_td.Text & "'))" & _
        " ORDER BY tblbuilding.b_pin, tblbuilding.b_arp", oCon_Svr, adOpenStatic, adLockReadOnly
    
    If RS_Building.EOF Then
        Set RS_Machinery = New ADODB.Recordset
        RS_Machinery.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_status" & _
            " From tblmachinery" & _
            " WHERE (((tblmachinery.m_arp)='" & txt_td.Text & "'))" & _
            " ORDER BY tblmachinery.m_pin, tblmachinery.m_arp", oCon_Svr, adOpenStatic, adLockReadOnly
        
        'Call Get_LocationM
        
        Do While Not RS_Machinery.EOF
            
            If fg_pin.TextMatrix(1, 1) <> "" Then
                fg_pin.AddItem ""
                fg_pin.TextMatrix(fg_pin.Rows - 1, 1) = "Machinery"
                fg_pin.TextMatrix(fg_pin.Rows - 1, 2) = RS_Machinery("m_pin")
                fg_pin.TextMatrix(fg_pin.Rows - 1, 3) = RS_Machinery("m_arp")
                fg_pin.TextMatrix(fg_pin.Rows - 1, 4) = RS_Machinery("m_owner")
            Else
                fg_pin.TextMatrix(1, 1) = "Machinery"
                fg_pin.TextMatrix(1, 2) = RS_Machinery("m_pin")
                fg_pin.TextMatrix(1, 3) = RS_Machinery("m_arp")
                fg_pin.TextMatrix(1, 4) = RS_Machinery("m_owner")
            End If
        
            RS_Machinery.MoveNext
        Loop
    Else
        'Call Get_LocationB
        
        Do While Not RS_Building.EOF
        
            If fg_pin.TextMatrix(1, 1) <> "" Then
                fg_pin.AddItem ""
                fg_pin.TextMatrix(fg_pin.Rows - 1, 1) = "Building"
                fg_pin.TextMatrix(fg_pin.Rows - 1, 2) = RS_Building("b_pin")
                fg_pin.TextMatrix(fg_pin.Rows - 1, 3) = RS_Building("b_arp")
                fg_pin.TextMatrix(fg_pin.Rows - 1, 4) = RS_Building("ownr_name")
            Else
                fg_pin.TextMatrix(1, 1) = "Building"
                fg_pin.TextMatrix(1, 2) = RS_Building("b_pin")
                fg_pin.TextMatrix(1, 3) = RS_Building("b_arp")
                fg_pin.TextMatrix(1, 4) = RS_Building("ownr_name")
            End If
    
            RS_Building.MoveNext
        Loop
    End If
Else
    'Call Get_Location
    
    Do While Not RS_Land.EOF

        If fg_pin.TextMatrix(1, 1) <> "" Then
            fg_pin.AddItem ""
            fg_pin.TextMatrix(fg_pin.Rows - 1, 1) = "Land"
            fg_pin.TextMatrix(fg_pin.Rows - 1, 2) = RS_Land("lnd_pin")
            fg_pin.TextMatrix(fg_pin.Rows - 1, 3) = RS_Land("lnd_arp")
            fg_pin.TextMatrix(fg_pin.Rows - 1, 4) = RS_Land("ownr_name")
        Else
            fg_pin.TextMatrix(1, 1) = "Land"
            fg_pin.TextMatrix(1, 2) = RS_Land("lnd_pin")
            fg_pin.TextMatrix(1, 3) = RS_Land("lnd_arp")
            fg_pin.TextMatrix(1, 4) = RS_Land("ownr_name")
        End If

        RS_Land.MoveNext
    Loop
End If

Set RS_Land = Nothing
Set RS_Building = Nothing
Set RS_Machinery = Nothing

End Sub

Private Sub Form_Load()

Call Get_Init

End Sub

Private Sub Get_Init()

fg_pin.Clear
fg_pin.Cols = 5
fg_pin.Rows = 2

'populate pin grid
fg_pin.ColWidth(0) = 200
fg_pin.ColWidth(1) = 1000
fg_pin.ColWidth(2) = 2000
fg_pin.ColWidth(3) = 1700
fg_pin.ColWidth(4) = 2500

fg_pin.TextMatrix(0, 1) = "Category"
fg_pin.TextMatrix(0, 2) = "PIN"
fg_pin.TextMatrix(0, 3) = "TD"
fg_pin.TextMatrix(0, 4) = "Owner"

fg_name.Clear
fg_name.Cols = 4
fg_name.Rows = 2

'populate name grid
fg_name.ColWidth(0) = 200
fg_name.ColWidth(1) = 2500
fg_name.ColWidth(2) = 3000
fg_name.ColWidth(3) = 500

fg_name.TextMatrix(0, 1) = "Name"
fg_name.TextMatrix(0, 2) = "Address"
fg_name.TextMatrix(0, 3) = "ID"

fg_namegrid.Clear
fg_namegrid.Cols = 5
fg_namegrid.Rows = 2

'populate name grid 2
fg_namegrid.ColWidth(0) = 200
fg_namegrid.ColWidth(1) = 1000
fg_namegrid.ColWidth(2) = 2000
fg_namegrid.ColWidth(3) = 1700
fg_namegrid.ColWidth(4) = 2500

fg_namegrid.TextMatrix(0, 1) = "Category"
fg_namegrid.TextMatrix(0, 2) = "PIN"
fg_namegrid.TextMatrix(0, 3) = "TD"
fg_namegrid.TextMatrix(0, 4) = "Owner"

End Sub

Private Sub txt_name_Change()
    txt_td.Text = ""
    Call Get_Init
End Sub

Private Sub txt_name_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call cmd_name_Click
End Sub

Private Sub txt_PIN_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call cmd_pin_Click
End Sub

Private Sub txt_td_Change()
    txt_name.Text = ""
    Call Get_Init
End Sub

Private Sub txt_td_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call cmd_td_Click
End Sub
