VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frm_tranupdate 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Transaction Updater"
   ClientHeight    =   6975
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7530
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6975
   ScaleWidth      =   7530
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_addc 
      Caption         =   "Add"
      Height          =   360
      Left            =   2775
      TabIndex        =   21
      Top             =   3810
      Width           =   645
   End
   Begin VB.CommandButton cmd_delb 
      Caption         =   "Delete"
      Height          =   255
      Left            =   6300
      TabIndex        =   20
      Top             =   5955
      Width           =   1005
   End
   Begin VB.CommandButton cmd_dela 
      Caption         =   "Delete"
      Height          =   255
      Left            =   6315
      TabIndex        =   19
      Top             =   3660
      Width           =   1005
   End
   Begin VB.CommandButton cmd_clearb 
      Caption         =   "Clear"
      Height          =   255
      Left            =   5280
      TabIndex        =   18
      Top             =   5955
      Width           =   1005
   End
   Begin VB.CommandButton cmd_cleara 
      Caption         =   "Clear"
      Height          =   255
      Left            =   5295
      TabIndex        =   17
      Top             =   3660
      Width           =   1005
   End
   Begin VB.CommandButton cmd_addb 
      Caption         =   "Find"
      Height          =   360
      Left            =   4080
      TabIndex        =   16
      Top             =   3810
      Visible         =   0   'False
      Width           =   645
   End
   Begin VB.CommandButton cmd_update 
      Caption         =   "Update"
      Height          =   435
      Left            =   5280
      TabIndex        =   15
      Top             =   6360
      Width           =   2025
   End
   Begin VB.TextBox txt_arpb 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   525
      TabIndex        =   14
      Top             =   3810
      Width           =   2235
   End
   Begin VB.CommandButton cmd_adda 
      Caption         =   "Add"
      Height          =   360
      Left            =   2805
      TabIndex        =   12
      Top             =   1455
      Width           =   645
   End
   Begin VB.TextBox txt_arpa 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   555
      TabIndex        =   11
      Top             =   1455
      Width           =   2235
   End
   Begin VB.TextBox txt_name 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   1590
      TabIndex        =   1
      Top             =   585
      Width           =   5655
   End
   Begin VB.ComboBox cmb_tcode 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1590
      Sorted          =   -1  'True
      TabIndex        =   2
      Top             =   975
      Width           =   5670
   End
   Begin MSMask.MaskEdBox txt_date 
      Height          =   330
      Left            =   1590
      TabIndex        =   0
      Top             =   195
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   582
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_Pending 
      Height          =   1455
      Left            =   240
      TabIndex        =   3
      Top             =   2205
      Width           =   7065
      _ExtentX        =   12462
      _ExtentY        =   2566
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_Done 
      Height          =   1455
      Left            =   240
      TabIndex        =   4
      Top             =   4500
      Width           =   7065
      _ExtentX        =   12462
      _ExtentY        =   2566
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "TD"
      Height          =   195
      Left            =   240
      TabIndex        =   13
      Top             =   3885
      Width           =   225
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "TD"
      Height          =   195
      Left            =   240
      TabIndex        =   10
      Top             =   1530
      Width           =   225
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   195
      Left            =   240
      TabIndex        =   9
      Top             =   255
      Width           =   345
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Name"
      Height          =   195
      Left            =   240
      TabIndex        =   8
      Top             =   630
      Width           =   420
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Transaction Code"
      Height          =   195
      Left            =   240
      TabIndex        =   7
      Top             =   1020
      Width           =   1260
   End
   Begin VB.Label Label20 
      BackColor       =   &H00800000&
      Caption         =   "Pin(s) to Cancel"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   240
      TabIndex        =   6
      Top             =   1980
      Width           =   7065
   End
   Begin VB.Label Label5 
      BackColor       =   &H00800000&
      Caption         =   "Pin(s) to Update Transaction Code"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   240
      TabIndex        =   5
      Top             =   4290
      Width           =   7065
   End
End
Attribute VB_Name = "frm_tranupdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmd_adda_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_Bldg As ADODB.Recordset
Dim RS_Mach As ADODB.Recordset

Dim Is_Ok As Boolean
Dim i As Long

Is_Ok = True

'check if td exist
For i = 1 To (fg_Pending.Rows - 1)
    If fg_Pending.TextMatrix(i, 3) = txt_arpa.Text Then
        Is_Ok = False
        Exit For
    End If
Next

If Is_Ok = True Then

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_status, tblland.lnd_tcode" & _
    " FROM tblland LEFT JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblland.lnd_arp)='" & txt_arpa.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Land.EOF
    If fg_Pending.TextMatrix(1, 1) = "" Then
        fg_Pending.TextMatrix(1, 1) = "Land"
        fg_Pending.TextMatrix(1, 2) = RS_Land("lnd_pin")
        fg_Pending.TextMatrix(1, 3) = RS_Land("lnd_arp")
        fg_Pending.TextMatrix(1, 4) = RS_Land("lnd_tcode")
        fg_Pending.TextMatrix(1, 5) = RS_Land("lnd_status")
        fg_Pending.TextMatrix(1, 6) = IIf(IsNull(RS_Land("ownr_name")), "", RS_Land("ownr_name"))
    Else
        fg_Pending.AddItem ""
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 1) = "Land"
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 2) = RS_Land("lnd_pin")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 3) = RS_Land("lnd_arp")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 4) = RS_Land("lnd_tcode")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 5) = RS_Land("lnd_status")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 6) = IIf(IsNull(RS_Land("ownr_name")), "", RS_Land("ownr_name"))
    End If
    
    RS_Land.MoveNext
Loop

Set RS_Bldg = New ADODB.Recordset
RS_Bldg.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_status, tblbuilding.b_tcode" & _
    " FROM tblbuilding INNER JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblbuilding.b_arp)='" & txt_arpa.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Bldg.EOF
    If fg_Pending.TextMatrix(1, 1) = "" Then
        fg_Pending.TextMatrix(1, 1) = "Building"
        fg_Pending.TextMatrix(1, 2) = RS_Bldg("b_pin")
        fg_Pending.TextMatrix(1, 3) = RS_Bldg("b_arp")
        fg_Pending.TextMatrix(1, 4) = RS_Bldg("b_tcode")
        fg_Pending.TextMatrix(1, 5) = RS_Bldg("b_status")
        fg_Pending.TextMatrix(1, 6) = IIf(IsNull(RS_Bldg("ownr_name")), "", RS_Bldg("ownr_name"))
    Else
        fg_Pending.AddItem ""
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 1) = "Building"
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 2) = RS_Bldg("b_pin")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 3) = RS_Bldg("b_arp")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 4) = RS_Bldg("b_tcode")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 5) = RS_Bldg("b_status")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 6) = IIf(IsNull(RS_Bldg("ownr_name")), "", RS_Bldg("ownr_name"))
    End If
    
    RS_Bldg.MoveNext
Loop

Set RS_Mach = New ADODB.Recordset
RS_Mach.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_tcode, tblmachinery.m_status" & _
    " From tblmachinery" & _
    " WHERE (((tblmachinery.m_arp)='" & txt_arpa.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Mach.EOF
    If fg_Pending.TextMatrix(1, 1) = "" Then
        fg_Pending.TextMatrix(1, 1) = "Machinery"
        fg_Pending.TextMatrix(1, 2) = RS_Mach("m_pin")
        fg_Pending.TextMatrix(1, 3) = RS_Mach("m_arp")
        fg_Pending.TextMatrix(1, 4) = RS_Mach("m_tcode")
        fg_Pending.TextMatrix(1, 5) = RS_Mach("m_status")
        fg_Pending.TextMatrix(1, 6) = IIf(IsNull(RS_Mach("m_owner")), "", RS_Mach("m_owner"))
    Else
        fg_Pending.AddItem ""
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 1) = "Machinery"
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 2) = RS_Mach("m_pin")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 3) = RS_Mach("m_arp")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 4) = RS_Mach("m_tcode")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 5) = RS_Mach("m_status")
        fg_Pending.TextMatrix((fg_Pending.Rows - 1), 6) = IIf(IsNull(RS_Mach("m_owner")), "", RS_Mach("m_owner"))
    End If

    RS_Mach.MoveNext
Loop

End If

Set RS_Land = Nothing
Set RS_Bldg = Nothing
Set RS_Mach = Nothing

txt_arpa.Text = ""

End Sub

Private Sub cmd_addb_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_Bldg As ADODB.Recordset
Dim RS_Mach As ADODB.Recordset

'clear all grids
Call cmd_cleara_Click
Call cmd_clearb_Click

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_status, tblland.lnd_tcode, tblland.lnd_std" & _
    " FROM tblland LEFT JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblland.lnd_arp)='" & txt_arpb.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Land.EOF Then txt_arpa.Text = RS_Land("lnd_std")

Do While Not RS_Land.EOF
    If fg_Done.TextMatrix(1, 1) = "" Then
        fg_Done.TextMatrix(1, 1) = "Land"
        fg_Done.TextMatrix(1, 2) = RS_Land("lnd_pin")
        fg_Done.TextMatrix(1, 3) = RS_Land("lnd_arp")
        fg_Done.TextMatrix(1, 4) = RS_Land("lnd_tcode")
        fg_Done.TextMatrix(1, 5) = RS_Land("lnd_status")
        fg_Done.TextMatrix(1, 6) = IIf(IsNull(RS_Land("ownr_name")), "", RS_Land("ownr_name"))
    Else
        fg_Done.AddItem ""
        fg_Done.TextMatrix((fg_Done.Rows - 1), 1) = "Land"
        fg_Done.TextMatrix((fg_Done.Rows - 1), 2) = RS_Land("lnd_pin")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 3) = RS_Land("lnd_arp")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 4) = RS_Land("lnd_tcode")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 5) = RS_Land("lnd_status")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 6) = IIf(IsNull(RS_Land("ownr_name")), "", RS_Land("ownr_name"))
    End If
    
    RS_Land.MoveNext
Loop

Set RS_Bldg = New ADODB.Recordset
RS_Bldg.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_status, tblbuilding.b_tcode, tblbuilding.b_std" & _
    " FROM tblbuilding INNER JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblbuilding.b_arp)='" & txt_arpb.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Bldg.EOF Then txt_arpa.Text = RS_Bldg("b_std")

Do While Not RS_Bldg.EOF
    If fg_Done.TextMatrix(1, 1) = "" Then
        fg_Done.TextMatrix(1, 1) = "Building"
        fg_Done.TextMatrix(1, 2) = RS_Bldg("b_pin")
        fg_Done.TextMatrix(1, 3) = RS_Bldg("b_arp")
        fg_Done.TextMatrix(1, 4) = RS_Bldg("b_tcode")
        fg_Done.TextMatrix(1, 5) = RS_Bldg("b_status")
        fg_Done.TextMatrix(1, 6) = IIf(IsNull(RS_Bldg("ownr_name")), "", RS_Bldg("ownr_name"))
    Else
        fg_Done.AddItem ""
        fg_Done.TextMatrix((fg_Done.Rows - 1), 1) = "Building"
        fg_Done.TextMatrix((fg_Done.Rows - 1), 2) = RS_Bldg("b_pin")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 3) = RS_Bldg("b_arp")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 4) = RS_Bldg("b_tcode")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 5) = RS_Bldg("b_status")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 6) = IIf(IsNull(RS_Bldg("ownr_name")), "", RS_Bldg("ownr_name"))
    End If
    
    RS_Bldg.MoveNext
Loop

Set RS_Mach = New ADODB.Recordset
RS_Mach.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_tcode, tblmachinery.m_status, tblmachinery.m_std" & _
    " From tblmachinery" & _
    " WHERE (((tblmachinery.m_arp)='" & txt_arpb.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Mach.EOF Then txt_arpa.Text = RS_Mach("m_std")

Do While Not RS_Mach.EOF
    If fg_Done.TextMatrix(1, 1) = "" Then
        fg_Done.TextMatrix(1, 1) = "Machinery"
        fg_Done.TextMatrix(1, 2) = RS_Mach("m_pin")
        fg_Done.TextMatrix(1, 3) = RS_Mach("m_arp")
        fg_Done.TextMatrix(1, 4) = RS_Mach("m_tcode")
        fg_Done.TextMatrix(1, 5) = RS_Mach("m_status")
        fg_Done.TextMatrix(1, 6) = IIf(IsNull(RS_Mach("m_owner")), "", RS_Mach("m_owner"))
    Else
        fg_Done.AddItem ""
        fg_Done.TextMatrix((fg_Done.Rows - 1), 1) = "Machinery"
        fg_Done.TextMatrix((fg_Done.Rows - 1), 2) = RS_Mach("m_pin")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 3) = RS_Mach("m_arp")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 4) = RS_Mach("m_tcode")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 5) = RS_Mach("m_status")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 6) = IIf(IsNull(RS_Mach("m_owner")), "", RS_Mach("m_owner"))
    End If

    RS_Mach.MoveNext
Loop

Set RS_Land = Nothing
Set RS_Bldg = Nothing
Set RS_Mach = Nothing

Call cmd_adda_Click

End Sub

Private Sub cmd_addc_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_Bldg As ADODB.Recordset
Dim RS_Mach As ADODB.Recordset
Dim Is_Ok As Boolean
Dim i As Long

Is_Ok = True

'clear all grids
'Call cmd_cleara_Click
'Call cmd_clearb_Click

'check if td exist
For i = 1 To (fg_Done.Rows - 1)
    If fg_Done.TextMatrix(i, 3) = txt_arpb.Text Then
        Is_Ok = False
        Exit For
    End If
Next

If Is_Ok = True Then

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblowner.ownr_name, tblland.lnd_status, tblland.lnd_tcode, tblland.lnd_std" & _
    " FROM tblland LEFT JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblland.lnd_arp)='" & txt_arpb.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Land.EOF
    If fg_Done.TextMatrix(1, 1) = "" Then
        fg_Done.TextMatrix(1, 1) = "Land"
        fg_Done.TextMatrix(1, 2) = RS_Land("lnd_pin")
        fg_Done.TextMatrix(1, 3) = RS_Land("lnd_arp")
        fg_Done.TextMatrix(1, 4) = RS_Land("lnd_tcode")
        fg_Done.TextMatrix(1, 5) = RS_Land("lnd_status")
        fg_Done.TextMatrix(1, 6) = IIf(IsNull(RS_Land("ownr_name")), "", RS_Land("ownr_name"))
    Else
        fg_Done.AddItem ""
        fg_Done.TextMatrix((fg_Done.Rows - 1), 1) = "Land"
        fg_Done.TextMatrix((fg_Done.Rows - 1), 2) = RS_Land("lnd_pin")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 3) = RS_Land("lnd_arp")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 4) = RS_Land("lnd_tcode")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 5) = RS_Land("lnd_status")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 6) = IIf(IsNull(RS_Land("ownr_name")), "", RS_Land("ownr_name"))
    End If
    
    RS_Land.MoveNext
Loop

Set RS_Bldg = New ADODB.Recordset
RS_Bldg.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblowner.ownr_name, tblbuilding.b_status, tblbuilding.b_tcode, tblbuilding.b_std" & _
    " FROM tblbuilding INNER JOIN tblowner ON tblbuilding.b_ownerid = tblowner.ownr_ctrlno" & _
    " WHERE (((tblbuilding.b_arp)='" & txt_arpb.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Bldg.EOF
    If fg_Done.TextMatrix(1, 1) = "" Then
        fg_Done.TextMatrix(1, 1) = "Building"
        fg_Done.TextMatrix(1, 2) = RS_Bldg("b_pin")
        fg_Done.TextMatrix(1, 3) = RS_Bldg("b_arp")
        fg_Done.TextMatrix(1, 4) = RS_Bldg("b_tcode")
        fg_Done.TextMatrix(1, 5) = RS_Bldg("b_status")
        fg_Done.TextMatrix(1, 6) = IIf(IsNull(RS_Bldg("ownr_name")), "", RS_Bldg("ownr_name"))
    Else
        fg_Done.AddItem ""
        fg_Done.TextMatrix((fg_Done.Rows - 1), 1) = "Building"
        fg_Done.TextMatrix((fg_Done.Rows - 1), 2) = RS_Bldg("b_pin")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 3) = RS_Bldg("b_arp")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 4) = RS_Bldg("b_tcode")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 5) = RS_Bldg("b_status")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 6) = IIf(IsNull(RS_Bldg("ownr_name")), "", RS_Bldg("ownr_name"))
    End If
    
    RS_Bldg.MoveNext
Loop

Set RS_Mach = New ADODB.Recordset
RS_Mach.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner, tblmachinery.m_tcode, tblmachinery.m_status, tblmachinery.m_std" & _
    " From tblmachinery" & _
    " WHERE (((tblmachinery.m_arp)='" & txt_arpb.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Mach.EOF
    If fg_Done.TextMatrix(1, 1) = "" Then
        fg_Done.TextMatrix(1, 1) = "Machinery"
        fg_Done.TextMatrix(1, 2) = RS_Mach("m_pin")
        fg_Done.TextMatrix(1, 3) = RS_Mach("m_arp")
        fg_Done.TextMatrix(1, 4) = RS_Mach("m_tcode")
        fg_Done.TextMatrix(1, 5) = RS_Mach("m_status")
        fg_Done.TextMatrix(1, 6) = IIf(IsNull(RS_Mach("m_owner")), "", RS_Mach("m_owner"))
    Else
        fg_Done.AddItem ""
        fg_Done.TextMatrix((fg_Done.Rows - 1), 1) = "Machinery"
        fg_Done.TextMatrix((fg_Done.Rows - 1), 2) = RS_Mach("m_pin")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 3) = RS_Mach("m_arp")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 4) = RS_Mach("m_tcode")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 5) = RS_Mach("m_status")
        fg_Done.TextMatrix((fg_Done.Rows - 1), 6) = IIf(IsNull(RS_Mach("m_owner")), "", RS_Mach("m_owner"))
    End If

    RS_Mach.MoveNext
Loop

End If

Set RS_Land = Nothing
Set RS_Bldg = Nothing
Set RS_Mach = Nothing

txt_arpb.Text = ""

End Sub

Private Sub cmd_cleara_Click()
    
    fg_Pending.Clear
    fg_Pending.Rows = 2
    fg_Pending.Cols = 7
    
    fg_Pending.ColWidth(0) = 200
    fg_Pending.ColWidth(1) = 1500
    fg_Pending.ColWidth(2) = 2000
    fg_Pending.ColWidth(3) = 2000
    fg_Pending.ColWidth(4) = 1000
    fg_Pending.ColWidth(5) = 1000
    fg_Pending.ColWidth(6) = 3000

    fg_Pending.TextMatrix(0, 1) = "Classification"
    fg_Pending.TextMatrix(0, 2) = "PIN"
    fg_Pending.TextMatrix(0, 3) = "TD"
    fg_Pending.TextMatrix(0, 4) = "Code"
    fg_Pending.TextMatrix(0, 5) = "Status"
    fg_Pending.TextMatrix(0, 6) = "Owner"


End Sub

Private Sub cmd_clearb_Click()
    fg_Done.Clear
    
    fg_Done.Rows = 2
    fg_Done.Cols = 7
    
    fg_Done.ColWidth(0) = 200
    fg_Done.ColWidth(1) = 1500
    fg_Done.ColWidth(2) = 2000
    fg_Done.ColWidth(3) = 2000
    fg_Done.ColWidth(4) = 1000
    fg_Done.ColWidth(5) = 1000
    fg_Done.ColWidth(6) = 3000

    fg_Done.TextMatrix(0, 1) = "Classification"
    fg_Done.TextMatrix(0, 2) = "PIN"
    fg_Done.TextMatrix(0, 3) = "TD"
    fg_Done.TextMatrix(0, 4) = "Code"
    fg_Done.TextMatrix(0, 5) = "Status"
    fg_Done.TextMatrix(0, 6) = "Owner"
End Sub

Private Sub cmd_dela_Click()

If fg_Pending.Rows - 1 <> 1 Then
    fg_Pending.RemoveItem fg_Pending.Row
Else
    Call cmd_cleara_Click
End If

End Sub

Private Sub cmd_delb_Click()

If fg_Done.Rows - 1 <> 1 Then
    fg_Done.RemoveItem fg_Done.Row
Else
    Call cmd_clearb_Click
End If

End Sub

Private Sub cmd_update_Click()

Dim RS_Tran As ADODB.Recordset
Dim RS_Old As ADODB.Recordset
Dim RS_New As ADODB.Recordset
Dim RS_Cancel As ADODB.Recordset
Dim lCode As String
Dim lCtrlno As Long

If txt_date.Text <> "__/__/____" And txt_name.Text <> "" And cmb_tcode.Text <> "" And fg_Done.TextMatrix(1, 1) <> "" Then
    'update trnsaction table
    Set RS_Tran = New ADODB.Recordset
    RS_Tran.Open "SELECT * FROM tbltransactions" & _
        " WHERE (((tbltransactions.tran_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    RS_Tran.AddNew
    RS_Tran("tran_date") = txt_date.Text
    RS_Tran("tran_name") = txt_name.Text
    RS_Tran("tran_contact") = "@"
    
    Select Case cmb_tcode.Text
        Case "Subdivision (SD)"
            RS_Tran("tran_code") = "SD"
            lCode = "SD"
        Case "Consolidation (CS)"
            RS_Tran("tran_code") = "CS"
            lCode = "CS"
        Case "Discovery / New Declaration (DC)"
            RS_Tran("tran_code") = "DC"
            lCode = "DC"
        Case "Reassessment due to Physical Change (PC)"
            RS_Tran("tran_code") = "PC"
            lCode = "PC"
        Case "Reassessment due to Dispute in Assessed Value (DP)"
            RS_Tran("tran_code") = "DP"
            lCode = "DP"
        Case "Reassessment due to Partial Destruction of Property (DT)"
            RS_Tran("tran_code") = "DT"
            lCode = "DT"
        Case "Transfer (TRT)"
            RS_Tran("tran_code") = "TRT"
            lCode = "TRT"
        Case "Segregation (TR)"
            RS_Tran("tran_code") = "TRS"
            lCode = "TRS"
        Case "Reclassification (RC)"
            RS_Tran("tran_code") = "RC"
            lCode = "RC"
        Case "General Revision (GR)"
            RS_Tran("tran_code") = "GR"
            lCode = "GR"
        Case "Special Projects (SP)"
            RS_Tran("tran_code") = "SP"
            lCode = "SP"
    End Select
    
    RS_Tran("tran_desc") = cmb_tcode.Text
    RS_Tran("tran_status") = "D"
    RS_Tran("tran_1") = -1
    RS_Tran("tran_2") = -1
    RS_Tran("tran_3") = -1
    RS_Tran("tran_4") = -1
    RS_Tran("tran_5") = -1
    RS_Tran("tran_6") = -1
    RS_Tran("tran_notes") = "LM"
    RS_Tran.Update
    
    Set RS_Tran = Nothing
    
    'get control number
    Set RS_Tran = New ADODB.Recordset
    RS_Tran.Open "SELECT Max(tbltransactions.tran_ctrlno) AS mx" & _
        " FROM tbltransactions", oCon_Svr, adOpenStatic, adLockReadOnly
    
    If Not RS_Tran.EOF Then lCtrlno = RS_Tran("mx")
    
    'add to tran details (old)
    Set RS_Old = New ADODB.Recordset
    RS_Old.Open "SELECT * FROM tbltranold" & _
        " WHERE (((tbltranold.to_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    For i = 1 To (fg_Pending.Rows - 1)
        RS_Old.AddNew
        RS_Old("to_lnkctrlno") = lCtrlno
        RS_Old("to_category") = fg_Pending.TextMatrix(i, 1)
        RS_Old("to_pin") = fg_Pending.TextMatrix(i, 2)
        RS_Old("to_td") = UCase(fg_Pending.TextMatrix(i, 3))
        RS_Old.Update
        
        'cancel pins
        Select Case fg_Pending.TextMatrix(i, 1)
            Case "Land"
                Set RS_Cancel = New ADODB.Recordset
                RS_Cancel.Open "UPDATE tblland SET tblland.lnd_status = 'C'" & _
                    " WHERE (((tblland.lnd_arp)='" & fg_Pending.TextMatrix(i, 3) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            Case "Building"
                Set RS_Cancel = New ADODB.Recordset
                RS_Cancel.Open "UPDATE tblbuilding SET tblbuilding.b_status = 'C'" & _
                    " WHERE (((tblbuilding.b_arp)='" & fg_Pending.TextMatrix(i, 3) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            Case "Machinery"
                Set RS_Cancel = New ADODB.Recordset
                RS_Cancel.Open "UPDATE tblmachinery SET tblmachinery.m_status = 'C'" & _
                    " WHERE (((tblmachinery.m_arp)='" & fg_Pending.TextMatrix(i, 3) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
        End Select
        
        Set RS_Cancel = Nothing
    Next
    
    Set RS_Old = Nothing
    
    'add to tran details (new)
    Set RS_New = New ADODB.Recordset
    RS_New.Open "SELECT * FROM tbltrannew WHERE (((tbltrannew.tn_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    For i = 1 To (fg_Done.Rows - 1)
        RS_New.AddNew
        RS_New("tn_lnkctrlno") = lCtrlno
        RS_New("tn_category") = fg_Done.TextMatrix(i, 1)
        RS_New("tn_pin") = fg_Done.TextMatrix(i, 2)
        RS_New("tn_td") = UCase(fg_Done.TextMatrix(i, 3))
        RS_New.Update
        
        'update transaction code
        Select Case fg_Done.TextMatrix(i, 1)
            Case "Land"
                Set RS_Cancel = New ADODB.Recordset
                RS_Cancel.Open "UPDATE tblland SET tblland.lnd_tcode = '" & lCode & "'" & _
                    " WHERE (((tblland.lnd_arp)='" & fg_Done.TextMatrix(i, 3) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            Case "Building"
                Set RS_Cancel = New ADODB.Recordset
                RS_Cancel.Open "UPDATE tblbuilding SET tblbuilding.b_tcode = '" & lCode & "'" & _
                    " WHERE (((tblbuilding.b_arp)='" & fg_Done.TextMatrix(i, 3) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            Case "Machinery"
                Set RS_Cancel = New ADODB.Recordset
                RS_Cancel.Open "UPDATE tblmachinery SET tblmachinery.m_tcode = '" & lCode & "'" & _
                    " WHERE (((tblmachinery.m_arp)='" & fg_Done.TextMatrix(i, 3) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
        End Select
        
        Set RS_Cancel = Nothing
    Next
    
    Set RS_New = Nothing
    
    Call cmd_cleara_Click
    Call cmd_clearb_Click
    txt_name.Text = ""
    cmb_tcode.Text = ""
Else
    MsgBox "Invalid Entries!", vbCritical
End If

Set RS_Cancel = Nothing
Set RS_Old = Nothing
Set RS_New = Nothing
Set RS_Tran = Nothing

MsgBox "Done!", vbInformation

End Sub

Private Sub Form_Load()

    'add transaction desc
    cmb_tcode.AddItem "Subdivision (SD)"
    cmb_tcode.AddItem "Consolidation (CS)"
    cmb_tcode.AddItem "Discovery / New Declaration (DC)"
    cmb_tcode.AddItem "Reassessment due to Physical Change (PC)"
    cmb_tcode.AddItem "Reassessment due to Dispute in Assessed Value (DP)"
    cmb_tcode.AddItem "Reassessment due to Partial Destruction of Property (DT)"
    cmb_tcode.AddItem "Transfer (TRT)"
    cmb_tcode.AddItem "Segregation (TRS)"
    cmb_tcode.AddItem "Reclassification (RC)"
    'cmb_tcode.AddItem "General Revision (GR)"
    cmb_tcode.AddItem "Special Projects (SP)"
    
    Call Populate_Grids
    
End Sub

Private Sub Populate_Grids()

    fg_Pending.Rows = 2
    fg_Pending.Cols = 7
    
    fg_Pending.ColWidth(0) = 200
    fg_Pending.ColWidth(1) = 1500
    fg_Pending.ColWidth(2) = 2000
    fg_Pending.ColWidth(3) = 2000
    fg_Pending.ColWidth(4) = 1000
    fg_Pending.ColWidth(5) = 1000
    fg_Pending.ColWidth(6) = 3000

    fg_Pending.TextMatrix(0, 1) = "Classification"
    fg_Pending.TextMatrix(0, 2) = "PIN"
    fg_Pending.TextMatrix(0, 3) = "TD"
    fg_Pending.TextMatrix(0, 4) = "Code"
    fg_Pending.TextMatrix(0, 5) = "Status"
    fg_Pending.TextMatrix(0, 6) = "Owner"
    
    fg_Done.Rows = 2
    fg_Done.Cols = 7
    
    fg_Done.ColWidth(0) = 200
    fg_Done.ColWidth(1) = 1500
    fg_Done.ColWidth(2) = 2000
    fg_Done.ColWidth(3) = 2000
    fg_Done.ColWidth(4) = 1000
    fg_Done.ColWidth(5) = 1000
    fg_Done.ColWidth(6) = 3000

    fg_Done.TextMatrix(0, 1) = "Classification"
    fg_Done.TextMatrix(0, 2) = "PIN"
    fg_Done.TextMatrix(0, 3) = "TD"
    fg_Done.TextMatrix(0, 4) = "Code"
    fg_Done.TextMatrix(0, 5) = "Status"
    fg_Done.TextMatrix(0, 6) = "Owner"

End Sub

Private Sub txt_arpb_Change()

'Call cmd_cleara_Click
'Call cmd_clearb_Click

'txt_arpa.Text = ""

End Sub

Private Sub txt_arpb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call cmd_addb_Click
End Sub

Private Sub txt_date_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_name_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub
