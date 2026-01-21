VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_ownersaudit 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Owner's Audit Module"
   ClientHeight    =   5745
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6840
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   6840
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txt_merge 
      Height          =   285
      Left            =   5520
      Locked          =   -1  'True
      TabIndex        =   10
      Top             =   3885
      Visible         =   0   'False
      Width           =   705
   End
   Begin VB.TextBox txt_ref 
      Height          =   285
      Left            =   4725
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   3885
      Visible         =   0   'False
      Width           =   705
   End
   Begin VB.CommandButton cmd_mergeall 
      Caption         =   "Merge all properties from affected to reference"
      Height          =   345
      Left            =   3120
      TabIndex        =   8
      Top             =   5175
      Width           =   3495
   End
   Begin VB.TextBox txt_mergeinfo 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   4725
      Width           =   5535
   End
   Begin VB.TextBox txt_refinfo 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   4320
      Width           =   5535
   End
   Begin VB.CommandButton cmd_merge 
      Caption         =   "Set this record for merging"
      Height          =   315
      Left            =   1590
      TabIndex        =   3
      Top             =   3870
      Width           =   2145
   End
   Begin VB.CommandButton cmd_ref 
      Caption         =   "Set as Reference"
      Height          =   315
      Left            =   165
      TabIndex        =   2
      Top             =   3870
      Width           =   1425
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_Pending 
      Height          =   3450
      Left            =   165
      TabIndex        =   0
      Top             =   375
      Width           =   6450
      _ExtentX        =   11377
      _ExtentY        =   6085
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
      AutoSize        =   -1  'True
      Caption         =   "Affected"
      Height          =   195
      Left            =   180
      TabIndex        =   6
      Top             =   4800
      Width           =   600
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Reference"
      Height          =   195
      Left            =   180
      TabIndex        =   4
      Top             =   4395
      Width           =   750
   End
   Begin VB.Label Label20 
      BackColor       =   &H00800000&
      Caption         =   "Owner's List"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   165
      TabIndex        =   1
      Top             =   150
      Width           =   6450
   End
End
Attribute VB_Name = "frm_ownersaudit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_merge_Click()

If fg_Pending.TextMatrix(fg_Pending.Row, 1) <> "" And fg_Pending.TextMatrix(fg_Pending.Row, 3) <> txt_ref.Text Then
    txt_mergeinfo.Text = fg_Pending.TextMatrix(fg_Pending.Row, 1)
    txt_merge.Text = fg_Pending.TextMatrix(fg_Pending.Row, 3)
End If

End Sub

Private Sub cmd_mergeall_Click()

Dim RS_Update As ADODB.Recordset

If txt_ref.Text <> "" And txt_merge.Text <> "" Then
    'land
    Set RS_Update = New ADODB.Recordset
    RS_Update.Open "UPDATE tblland SET tblland.lnd_ownerid = " & Val(txt_ref.Text) & _
        " WHERE (((tblland.lnd_ownerid)=" & Val(txt_merge.Text) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    Set RS_Update = Nothing
    
    'building
    Set RS_Update = New ADODB.Recordset
    RS_Update.Open "UPDATE tblbuilding SET tblbuilding.b_ownerid =" & Val(txt_ref.Text) & _
        " WHERE (((tblbuilding.b_ownerid)=" & Val(txt_merge.Text) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    Set RS_Update = Nothing
    
    'machinery
    Set RS_Update = New ADODB.Recordset
    RS_Update.Open "UPDATE tblmachinery SET tblmachinery.m_owner = '" & txt_refinfo.Text & "'" & _
        " WHERE (((tblmachinery.m_owner)='" & txt_mergeinfo.Text & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    Set RS_Update = Nothing
    
    'delete owner
    Set RS_Update = New ADODB.Recordset
    RS_Update.Open "DELETE FROM tblowner" & _
        " WHERE (((tblowner.ownr_ctrlno)=" & (txt_merge.Text) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    Set RS_Update = Nothing
    
    'MsgBox "Done", vbInformation + vbOKOnly, "Information!"
    txt_ref.Text = ""
    txt_merge.Text = ""
    txt_refinfo.Text = ""
    txt_mergeinfo.Text = ""
    
    Call Form_Load
End If

Set RS_Update = Nothing

End Sub

Private Sub cmd_ref_Click()

If fg_Pending.TextMatrix(fg_Pending.Row, 1) <> "" Then
    txt_refinfo.Text = fg_Pending.TextMatrix(fg_Pending.Row, 1)
    txt_ref.Text = fg_Pending.TextMatrix(fg_Pending.Row, 3)
End If

End Sub

Private Sub Form_Load()

Dim RS_OwnerDtl As ADODB.Recordset

Set RS_OwnerDtl = New ADODB.Recordset
RS_OwnerDtl.Open "SELECT tblowner.ownr_name, tblowner.ownr_address, tblowner.ownr_ctrlno From tblowner ORDER BY tblowner.ownr_name", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_OwnerDtl.EOF Then
    Set fg_Pending.DataSource = RS_OwnerDtl
    Call Owners_Update
Else
    Call Owners_Init
End If

Set RS_OwnerDtl = Nothing

End Sub

Public Sub Owners_Update()

'fg_Pending.Clear
'fg_Pending.Rows = 2
'fg_Pending.Cols = 4

fg_Pending.ColWidth(0) = 200
fg_Pending.ColWidth(1) = 2500
fg_Pending.ColWidth(2) = 2500
fg_Pending.ColWidth(3) = 500

fg_Pending.TextMatrix(0, 1) = "Name"
fg_Pending.TextMatrix(0, 2) = "Address"
fg_Pending.TextMatrix(0, 3) = "ID"

End Sub

Public Sub Owners_Init()

fg_Pending.Clear
fg_Pending.Rows = 2
fg_Pending.Cols = 4

fg_Pending.ColWidth(0) = 200
fg_Pending.ColWidth(1) = 2500
fg_Pending.ColWidth(2) = 2500
fg_Pending.ColWidth(3) = 500

fg_Pending.TextMatrix(0, 1) = "Name"
fg_Pending.TextMatrix(0, 2) = "Address"
fg_Pending.TextMatrix(0, 3) = "ID"

End Sub

