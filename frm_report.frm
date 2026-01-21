VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frm_report 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "FAAS"
   ClientHeight    =   5595
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8445
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5595
   ScaleWidth      =   8445
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_generate 
      Caption         =   "Generate"
      Height          =   360
      Left            =   195
      TabIndex        =   1
      Top             =   195
      Width           =   1290
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_details 
      Height          =   4770
      Left            =   195
      TabIndex        =   0
      Top             =   645
      Width           =   8070
      _ExtentX        =   14235
      _ExtentY        =   8414
      _Version        =   393216
      AllowUserResizing=   1
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
End
Attribute VB_Name = "frm_report"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_generate_Click()

Dim RS_Details As ADODB.Recordset

Set RS_Details = New ADODB.Recordset
RS_Details.Open "SELECT tblLand.lnd_pin, tblLand.lnd_arp, tblLand.lnd_tcode,tblOwner.ownr_name, tblOwner.ownr_address, tblLand.lnd_admin, tblLand.lnd_north, tblLand.lnd_east, tblLand.lnd_south, tblLand.lnd_west, tblLand.lnd_user, tblLand.lnd_time, tblLand.lnd_ctrlno" & _
    " FROM tblLand INNER JOIN tblOwner ON tblLand.lnd_ownerid = tblOwner.ownr_ctrlno" & _
    " ORDER BY tblLand.lnd_ctrlno DESC", oCon_Svr, adOpenStatic, adLockReadOnly

Set fg_details.DataSource = RS_Details

Set RS_Details = Nothing

fg_details.ColWidth(0) = 200
fg_details.ColWidth(1) = 1700

End Sub

