VERSION 5.00
Begin VB.Form frm_Location 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Location Editor"
   ClientHeight    =   1455
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4620
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1455
   ScaleWidth      =   4620
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmb_mun 
      Height          =   315
      Left            =   1125
      TabIndex        =   0
      Top             =   465
      Width           =   3285
   End
   Begin VB.CommandButton cmd_save 
      Caption         =   "Apply"
      Height          =   375
      Left            =   3330
      TabIndex        =   2
      Top             =   900
      Width           =   1080
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Province of Misamis Oriental"
      Height          =   195
      Left            =   240
      TabIndex        =   3
      Top             =   165
      Width           =   1995
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Municipality"
      Height          =   195
      Left            =   225
      TabIndex        =   1
      Top             =   525
      Width           =   825
   End
End
Attribute VB_Name = "frm_Location"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_save_Click()

Dim RS_Loc As ADODB.Recordset

If cmb_mun.Text <> "" Then
    Set RS_Loc = New ADODB.Recordset
    RS_Loc.Open "SELECT * FROM tbllocation", oCon_Svr, adOpenStatic, adLockOptimistic
    
    If Not RS_Loc.EOF Then
        RS_Loc("loc_mask") = "052." & Format(Val(Left(cmb_mun.Text, 3)), "00")
        RS_Loc.Update
    Else
        RS_Loc.AddNew
        RS_Loc("loc_mask") = "052." & Format(Val(Left(cmb_mun.Text, 3)), "00")
        RS_Loc.Update
    End If
    
    pMask = "052." & Format(Val(Left(cmb_mun.Text, 3)), "00")
    
    'RS_Loc.Open "UPDATE Location SET Location.loc_mask = '052." & Val(Left(cmb_mun.Text, 3)) & "'", oCon_Svr, adOpenStatic, adLockOptimistic
    'pMask = "052." & Val(Left(cmb_mun.Text, 3))
Else
    MsgBox "Invalid Entries"
End If

Set RS_Loc = Nothing

Unload Me

End Sub

Private Sub Form_Load()

Call Populate_Combo

End Sub

Private Sub Populate_Combo()

Dim RS_Prov, RS_Mun As ADODB.Recordset

'Set RS_Prov = New ADODB.Recordset
'RS_Prov.Open "SELECT tblprovince.prov_ctrlno, tblprovince.prov_code, tblprovince.prov_desc" & _
'    " From tblprovince" & _
'    " ORDER BY tblprovince.prov_desc;", oCon_Svr, adOpenStatic, adLockReadOnly

'Set cmb_province.RowSource = RS_Prov
'cmb_province.ListField = "prov_desc"
'cmb_province.BoundColumn = "prov_code"

Set RS_Prov = Nothing

Set RS_Mun = New ADODB.Recordset
RS_Mun.Open "SELECT tblmunicipality.mun_ctrlno, tblmunicipality.mun_code, tblmunicipality.mun_desc, tblmunicipality.mun_lnkctrno" & _
    " From tblmunicipality" & _
    " ORDER BY tblmunicipality.mun_desc", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Mun.EOF

    cmb_mun.AddItem Format(RS_Mun("mun_code"), "000") & " " & RS_Mun("mun_desc")

    RS_Mun.MoveNext
Loop

Set RS_Mun = Nothing

End Sub

