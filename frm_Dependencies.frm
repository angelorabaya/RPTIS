VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_Dependencies 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Dependencies"
   ClientHeight    =   3270
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5685
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3270
   ScaleWidth      =   5685
   StartUpPosition =   2  'CenterScreen
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid dg_dependencies 
      Height          =   2820
      Left            =   195
      TabIndex        =   0
      Top             =   210
      Width           =   5280
      _ExtentX        =   9313
      _ExtentY        =   4974
      _Version        =   393216
      AllowBigSelection=   0   'False
      FocusRect       =   2
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
End
Attribute VB_Name = "frm_Dependencies"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public pCtrlno As Long

Private Sub Form_Load()

Call Get_Init
Call Populate_Grids

End Sub

Private Sub Populate_Grids()

Dim RS_Land As ADODB.Recordset
Dim RS_Building As ADODB.Recordset
Dim RS_Machinery As ADODB.Recordset

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblland.lnd_ownerid" & _
    " From tblland" & _
    " Where (((tblland.lnd_ownerid) = " & pCtrlno & "))" & _
    " ORDER BY tblland.lnd_pin", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Land.EOF
    If dg_dependencies.TextMatrix(1, 1) = "" Then
        dg_dependencies.TextMatrix(1, 1) = "Land"
        dg_dependencies.TextMatrix(1, 2) = RS_Land("lnd_pin")
        dg_dependencies.TextMatrix(1, 3) = RS_Land("lnd_arp")
    Else
        dg_dependencies.AddItem ""
        dg_dependencies.TextMatrix(dg_dependencies.Rows - 1, 1) = "Land"
        dg_dependencies.TextMatrix(dg_dependencies.Rows - 1, 2) = RS_Land("lnd_pin")
        dg_dependencies.TextMatrix(dg_dependencies.Rows - 1, 3) = RS_Land("lnd_arp")
    End If
    
    RS_Land.MoveNext
Loop

Set RS_Building = New ADODB.Recordset
RS_Building.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblbuilding.b_ownerid" & _
    " From tblbuilding" & _
    " Where (((tblbuilding.b_ownerid) = " & pCtrlno & "))" & _
    " ORDER BY tblbuilding.b_pin", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Building.EOF
    If dg_dependencies.TextMatrix(1, 1) = "" Then
        dg_dependencies.TextMatrix(1, 1) = "Building"
        dg_dependencies.TextMatrix(1, 2) = RS_Building("b_pin")
        dg_dependencies.TextMatrix(1, 3) = RS_Building("b_arp")
    Else
        dg_dependencies.AddItem ""
        dg_dependencies.TextMatrix(dg_dependencies.Rows - 1, 1) = "Building"
        dg_dependencies.TextMatrix(dg_dependencies.Rows - 1, 2) = RS_Building("b_pin")
        dg_dependencies.TextMatrix(dg_dependencies.Rows - 1, 3) = RS_Building("b_arp")
    End If
    
    RS_Building.MoveNext
Loop

Set RS_Machinery = New ADODB.Recordset
RS_Machinery.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_owner" & _
    " From tblmachinery" & _
    " WHERE (((tblmachinery.m_owner)='" & frm_Owners.dg_owners.TextMatrix(frm_Owners.dg_owners.Row, 1) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Machinery.EOF
    If dg_dependencies.TextMatrix(1, 1) = "" Then
        dg_dependencies.TextMatrix(1, 1) = "Machinery"
        dg_dependencies.TextMatrix(1, 2) = RS_Machinery("m_pin")
        dg_dependencies.TextMatrix(1, 3) = RS_Machinery("m_arp")
    Else
        dg_dependencies.AddItem ""
        dg_dependencies.TextMatrix(dg_dependencies.Rows - 1, 1) = "Machinery"
        dg_dependencies.TextMatrix(dg_dependencies.Rows - 1, 2) = RS_Machinery("m_pin")
        dg_dependencies.TextMatrix(dg_dependencies.Rows - 1, 3) = RS_Machinery("m_arp")
    End If
    
    RS_Machinery.MoveNext
Loop

Set RS_Land = Nothing
Set RS_Building = Nothing
Set RS_Machinery = Nothing

End Sub

Private Sub Get_Init()

dg_dependencies.Cols = 4
dg_dependencies.Rows = 2

dg_dependencies.ColWidth(0) = 200
dg_dependencies.ColWidth(1) = 1000
dg_dependencies.ColWidth(2) = 2000
dg_dependencies.ColWidth(3) = 1700

dg_dependencies.TextMatrix(0, 1) = "Category"
dg_dependencies.TextMatrix(0, 2) = "PIN"
dg_dependencies.TextMatrix(0, 3) = "TD"

End Sub
