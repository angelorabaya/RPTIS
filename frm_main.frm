VERSION 5.00
Object = "{B8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.TaskPanel.v13.2.1.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frm_main 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Provincial Assessor's RPTIS"
   ClientHeight    =   5625
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   4455
   FillColor       =   &H00400000&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5625
   ScaleWidth      =   4455
   StartUpPosition =   2  'CenterScreen
   Begin XtremeTaskPanel.TaskPanel wndTaskPanel 
      Height          =   4350
      Left            =   240
      TabIndex        =   1
      Top             =   1080
      Width           =   3990
      _Version        =   851970
      _ExtentX        =   7038
      _ExtentY        =   7673
      _StockProps     =   64
      Behaviour       =   2
      ItemLayout      =   2
      HotTrackStyle   =   3
      BorderStyle     =   4
      EnableAnimation =   -1  'True
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   8454016
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm_main.frx":0000
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm_main.frx":0A12
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm_main.frx":1424
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm_main.frx":1E36
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Image Image1 
      Height          =   900
      Left            =   240
      Picture         =   "frm_main.frx":2848
      Top             =   90
      Width           =   900
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Real Property Tax Information System"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   240
      Left            =   1230
      TabIndex        =   2
      Top             =   525
      Width           =   2685
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Provincial Assessor"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   300
      Left            =   1230
      TabIndex        =   0
      Top             =   225
      Width           =   2850
   End
End
Attribute VB_Name = "frm_main"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_bldg_Click()
    frm_BUILDING.Show 0, Me
End Sub

Private Sub cmd_class_Click()
    frm_Classification.Show 0, Me
End Sub

Private Sub cmd_Land_Click()
    frm_LAND.Show 0, Me
End Sub

Private Sub cmd_location_Click()

'If UCase(pUser) = "ADMIN" Then
    'show location form
    frm_Location.Show 0, Me
'End If

End Sub

Private Sub cmd_Transaction_Click()
    frm_Transactions.Show 0, Me
End Sub

Private Sub cmd_users_Click()

'If UCase(pUser) = "ADMIN" Then
    frm_Users.Show 0, Me
'Else
'    MsgBox "You do not have permission for this module!", vbCritical, "Warning!"
'End If

End Sub

Private Sub cmd_Property_Click()
    frm_Owners.pOwner = "X"
    frm_Owners.Show 0, Me
End Sub

Private Sub cmd_Memoranda_Click()
    frm_memoranda.Show 0, Me
End Sub

Private Sub cmd_Signatories_Click()
    frm_signatories.Show 0, Me
End Sub

Private Sub cmd_StrucParts_Click()
    frm_sparts.Show 0, Me
End Sub

Private Sub cmd_Materials_Click()
    frm_mused.Show 0, Me
End Sub

Private Sub Get_Mask()

Dim RS_Location As ADODB.Recordset

Set RS_Location = New ADODB.Recordset
RS_Location.Open "select * from tbllocation", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Location.EOF Then
    If RS_Location("loc_mask") <> "None" Then
        pMask = RS_Location("loc_mask")
        'frm_LAND.Show 0, Me
    Else
        MsgBox "Please specify location", vbCritical, "Warning!"
    End If
Else
    MsgBox "User altered the database", vbCritical, "Warning!"
End If

End Sub

Private Sub cmd_StrucType_Click()
    frm_SType.Show 0, Me
End Sub

Private Sub Form_Load()

'Set oCon_Svr = New ADODB.Connection
'oCon_Svr.Open "Provider=MSDASQL.1;Persist Security Info=False;Data Source=Assessor"
'oCon_Svr.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\ProvAssessor\Prov_Assessors.mdb;Persist Security Info=False"
'oCon_Svr.Open "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=PASSORPTIS;Data Source=PASSO-SRV"

Call CreateTaskPanel
Call Get_Mask

End Sub

Private Sub CreateTaskPanel()

    Dim Group As TaskPanelGroup
    Dim Item As TaskPanelGroupItem
    Dim i As Long
    
    Set Group = wndTaskPanel.Groups.Add(0, "Administration")
    Group.ToolTip = "Only administrators are authorized to perform these tasks."
    Group.Special = True
    'Group.Font.Name = "Lucida Sans"
    Group.Font.Size = 10
    
    Group.Items.Add 1, "Add Users", xtpTaskItemTypeLink, 1
    Group.Items.Add 2, "Set Location", xtpTaskItemTypeLink, 1
    Group.Items.Add 19, "Cancellation/Deletion of Receipt", xtpTaskItemTypeLink, 1
    'Group.Items.Add 20, "Modify Receipt", xtpTaskItemTypeLink, 1
    
    Group.Items.Item(1).Font.Size = 10
    Group.Items.Item(2).Font.Size = 10
    Group.Items.Item(3).Font.Size = 10
    'Group.Items.Item(4).Font.Size = 10
    
    Set Group = wndTaskPanel.Groups.Add(0, "Utilities")
    Group.ToolTip = "Use this modules for auditing."
    Group.Special = True
    Group.Font.Size = 10
    
    Group.Items.Add 30, "Owners Audit", xtpTaskItemTypeLink, 4
    Group.Items.Add 31, "Transaction Updater", xtpTaskItemTypeLink, 4
    'Group.Items.Add 32, "Computation Verifier", xtpTaskItemTypeLink, 4
    Group.Items.Add 33, "Update Values", xtpTaskItemTypeLink, 4
    Group.Items.Add 34, "Audit Data by Barangay", xtpTaskItemTypeLink, 4
    
    Group.Items.Item(1).Font.Size = 10
    Group.Items.Item(2).Font.Size = 10
    Group.Items.Item(3).Font.Size = 10
    Group.Items.Item(4).Font.Size = 10

    Set Group = wndTaskPanel.Groups.Add(0, "Maintenance")
    Group.ToolTip = "These modules are needed for the RPTIS."
    Group.Special = True
    Group.Font.Size = 10
    
    Group.Items.Add 3, "Property Owners", xtpTaskItemTypeLink, 4
    Group.Items.Add 4, "Memoranda", xtpTaskItemTypeLink, 4
    Group.Items.Add 5, "Signatories", xtpTaskItemTypeLink, 4
    Group.Items.Add 6, "Materials Used", xtpTaskItemTypeLink, 4
    Group.Items.Add 7, "Structural Parts", xtpTaskItemTypeLink, 4
    Group.Items.Add 8, "Structural Type", xtpTaskItemTypeLink, 4
    Group.Items.Add 9, "Classifications", xtpTaskItemTypeLink, 4
        
    Group.Items.Item(1).Font.Size = 10
    Group.Items.Item(2).Font.Size = 10
    Group.Items.Item(3).Font.Size = 10
    Group.Items.Item(4).Font.Size = 10
    Group.Items.Item(5).Font.Size = 10
    Group.Items.Item(6).Font.Size = 10
    Group.Items.Item(7).Font.Size = 10
    'Group.Items.Item(8).Font.Size = 10
    'Group.Items.Item(9).Font.Size = 10
    
    Set Group = wndTaskPanel.Groups.Add(0, "Assessor's Modules")
    Group.ToolTip = "These modules are for assessors only."
    Group.Special = True
    Group.Font.Size = 10
    
    Group.Items.Add 10, "Land", xtpTaskItemTypeLink, 3
    Group.Items.Add 11, "Building", xtpTaskItemTypeLink, 3
    Group.Items.Add 12, "Machinery", xtpTaskItemTypeLink, 3
    Group.Items.Add 13, "Transaction", xtpTaskItemTypeLink, 3
    Group.Items.Add 14, "Reports", xtpTaskItemTypeLink, 3
    
    Group.Items.Item(1).Font.Size = 10
    Group.Items.Item(2).Font.Size = 10
    Group.Items.Item(3).Font.Size = 10
    Group.Items.Item(4).Font.Size = 10
    Group.Items.Item(5).Font.Size = 10
    
    Set Group = wndTaskPanel.Groups.Add(0, "Treasury Modules")
    Group.ToolTip = "These modules are for treasurers office only."
    Group.Special = True
    Group.Font.Size = 10
    
    Group.Items.Add 15, "Charge Generator", xtpTaskItemTypeLink, 2
    'Group.Items.Add 16, "Adjustment Balance Forwarded (ABF)", xtpTaskItemTypeLink, 2
    'Group.Items.Add 17, "Billing Info", xtpTaskItemTypeLink, 2
    Group.Items.Add 17, "Cashiering", xtpTaskItemTypeLink, 2
    Group.Items.Add 18, "Reports", xtpTaskItemTypeLink, 2
    
    Group.Items.Item(1).Font.Size = 10
    Group.Items.Item(2).Font.Size = 10
    Group.Items.Item(3).Font.Size = 10
    'Group.Items.Item(4).Font.Size = 10
    'Group.Items.Item(5).Font.Size = 10
    
    wndTaskPanel.SetImageList ImageList1
    wndTaskPanel.SetMargins 5, 5, 5, 5, 5
    
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

'If Button = 2 Then
'    If UCase(pUser) = "ADMIN" Then
'        'show location form
'        frm_Location.Show 0, Me
'    End If
'End If

End Sub

Private Sub Form_Unload(Cancel As Integer)

'Set oCon_Svr = Nothing
Unload frm_login

End Sub

Private Sub cmd_Machinery_Click()
    frm_MACHINERY.Show 0, Me
End Sub

Private Sub wndTaskPanel_ItemClick(ByVal Item As XtremeTaskPanel.ITaskPanelGroupItem)

Dim lmsg As String

lmsg = "Access Denied!"

Select Case Item.ID
    Case 1
        If pRights(1, 1) = "Y" Then
            Call cmd_users_Click
        Else
            MsgBox lmsg
        End If
    Case 2
        If pRights(1, 1) = "Y" Then
            Call cmd_location_Click
        Else
            MsgBox lmsg
        End If
    Case 3
        If pRights(2, 1) = "Y" Then
            Call cmd_Property_Click
        Else
            MsgBox lmsg
        End If
    Case 4
        If pRights(2, 1) = "Y" Then
            Call cmd_Memoranda_Click
        Else
            MsgBox lmsg
        End If
    Case 5
        If pRights(2, 1) = "Y" Then
            Call cmd_Signatories_Click
        Else
            MsgBox lmsg
        End If
    Case 6
        If pRights(2, 1) = "Y" Then
            Call cmd_Materials_Click
        Else
            MsgBox lmsg
        End If
    Case 7
        If pRights(2, 1) = "Y" Then
            Call cmd_StrucParts_Click
        Else
            MsgBox lmsg
        End If
    Case 8
        If pRights(2, 1) = "Y" Then
            Call cmd_StrucType_Click
        Else
            MsgBox lmsg
        End If
    Case 9
        If pRights(2, 1) = "Y" Then
            Call cmd_class_Click
        Else
            MsgBox lmsg
        End If
    Case 10
        If pRights(2, 1) = "Y" Then
            Call cmd_Land_Click
        Else
            MsgBox lmsg
        End If
    Case 11
        If pRights(2, 1) = "Y" Then
            Call cmd_bldg_Click
        Else
            MsgBox lmsg
        End If
    Case 12
        If pRights(2, 1) = "Y" Then
            cmd_Machinery_Click
        Else
            MsgBox lmsg
        End If
    Case 13
        If pRights(2, 1) = "Y" Then
            cmd_Transaction_Click
        Else
            MsgBox lmsg
        End If
    Case 14
        If pRights(2, 1) = "Y" Then
            frm_assessorreports.Show 0, Me
        Else
            MsgBox lmsg
        End If
    Case 15
        If pRights(3, 1) = "Y" Then
            Call cmd_ChargeGen_Click
        Else
            MsgBox lmsg
        End If
    Case 16
        If pRights(3, 1) = "Y" Then
            frm_ABF.Show
        Else
            MsgBox lmsg
        End If
    Case 17
        If pRights(3, 1) = "Y" Then
            frm_Cashiering.Show 0, Me
        Else
            MsgBox lmsg
        End If
    Case 30
        frm_ownersaudit.Show 0, Me
    Case 31
        frm_tranupdate.Show 0, Me
    Case 32
        frm_calcverify.Show
    Case 33
        frm_calculations.Show 0, Me
    Case 34
        frm_MasterList.Show 0, Me
End Select

End Sub

Private Sub cmd_ChargeGen_Click()
    frm_ChargeGen.Show 0, Me
End Sub
