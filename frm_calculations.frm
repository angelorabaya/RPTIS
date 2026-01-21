VERSION 5.00
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_calculations 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Update Values"
   ClientHeight    =   1785
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1785
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin XtremeSuiteControls.ProgressBar pb_land 
      Height          =   375
      Left            =   1185
      TabIndex        =   3
      Top             =   225
      Width           =   3315
      _Version        =   851970
      _ExtentX        =   5847
      _ExtentY        =   661
      _StockProps     =   93
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin VB.CommandButton cmd_mach 
      Caption         =   "Machinery"
      Height          =   375
      Left            =   180
      TabIndex        =   2
      Top             =   1125
      Width           =   915
   End
   Begin VB.CommandButton cmd_bldg 
      Caption         =   "Building"
      Height          =   375
      Left            =   180
      TabIndex        =   1
      Top             =   675
      Width           =   915
   End
   Begin VB.CommandButton cmd_land 
      Caption         =   "Land"
      Height          =   375
      Left            =   180
      TabIndex        =   0
      Top             =   225
      Width           =   915
   End
   Begin XtremeSuiteControls.ProgressBar pb_bldg 
      Height          =   375
      Left            =   1185
      TabIndex        =   4
      Top             =   675
      Width           =   3315
      _Version        =   851970
      _ExtentX        =   5847
      _ExtentY        =   661
      _StockProps     =   93
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin XtremeSuiteControls.ProgressBar pb_mach 
      Height          =   375
      Left            =   1185
      TabIndex        =   5
      Top             =   1110
      Width           =   3315
      _Version        =   851970
      _ExtentX        =   5847
      _ExtentY        =   661
      _StockProps     =   93
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
End
Attribute VB_Name = "frm_calculations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmd_bldg_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_BU As ADODB.Recordset
Dim RS_Pa As ADODB.Recordset
Dim RS_Oi As ADODB.Recordset
Dim lva, lmv, la As Currency
Dim i As Long

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT Count(tblbuilding.b_ctrlno) AS tot" & _
    " FROM tblbuilding", oCon_Svrb, adOpenStatic, adLockOptimistic

If Not RS_Land.EOF Then pb_bldg.Max = RS_Land("tot")

Set RS_Land = New ADODB.Recordset
RS_Land.Open "select * from tblbuilding", oCon_Svrb, adOpenStatic, adLockReadOnly

Do While Not RS_Land.EOF
    lva = 0
    lmv = 0
    la = 0
    Set RS_Pa = New ADODB.Recordset
    RS_Pa.Open "SELECT tblbuildingpa.bpa_alevel, Sum(tblbuildingpa.bpa_dmvalue) AS totmv, Sum(tblbuildingpa.bpa_farea) AS tota" & _
        " From tblbuildingpa" & _
        " Where (((tblbuildingpa.bpa_lnkctrlno) = " & RS_Land("b_ctrlno") & "))" & _
        " GROUP BY tblbuildingpa.bpa_alevel", oCon_Svrb, adOpenStatic, adLockReadOnly
    
    Do While Not RS_Pa.EOF
        lmv = lmv + RS_Pa("totmv")
        la = la + RS_Pa("tota")
        lva = lva + ((Val(RS_Pa("totmv")) * Val(RS_Pa("bpa_alevel"))) / 100)
        RS_Pa.MoveNext
    Loop
    
    Set RS_Oi = New ADODB.Recordset
    RS_Oi.Open "SELECT tblbuildingcai.bai_alevel, Sum(tblbuildingcai.bai_dmvalue) AS totmv, Sum(tblbuildingcai.bai_farea) AS tota" & _
        " From tblbuildingcai" & _
        " Where (((tblbuildingcai.bai_lnkctrlno) = " & RS_Land("b_ctrlno") & "))" & _
        " GROUP BY tblbuildingcai.bai_alevel", oCon_Svrb, adOpenStatic, adLockReadOnly
    
    Do While Not RS_Oi.EOF
        lmv = lmv + RS_Oi("totmv")
        la = la + RS_Oi("tota")
        lva = lva + ((Val(RS_Oi("totmv")) * Val(RS_Oi("bai_alevel"))) / 100)
        RS_Oi.MoveNext
    Loop
    
    'RS_Land("b_avalue") = Nearten(lva)
    'RS_Land("b_mvalue") = lmv
    'RS_Land("b_area") = la
    'RS_Land.Update
    
    Set RS_BU = New ADODB.Recordset
    RS_BU.Open "UPDATE tblBuilding SET tblBuilding.b_avalue = " & Nearten(lva) & ", tblBuilding.b_mvalue = " & lmv & ", tblBuilding.b_area = " & la & _
        " WHERE (((tblBuilding.b_ctrlno)=" & RS_Land("b_ctrlno") & "))", oCon_Svrb, adOpenStatic, adLockOptimistic
    
    Set RS_BU = Nothing
    
    i = i + 1
    pb_bldg.Value = i
    RS_Land.MoveNext
Loop

Set RS_BU = Nothing
Set RS_Oi = Nothing
Set RS_Pa = Nothing
Set RS_Land = Nothing

MsgBox "Done!"

End Sub

Private Sub cmd_Land_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_LU As ADODB.Recordset
Dim RS_Pa As ADODB.Recordset
Dim RS_Oi As ADODB.Recordset
Dim lva, lmv, la As Currency
Dim i As Long

'On Error Resume Next

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT Count(tblland.lnd_ctrlno) AS tot" & _
    " FROM tblland", oCon_Svrb, adOpenStatic, adLockOptimistic

If Not RS_Land.EOF Then pb_land.Max = RS_Land("tot")

Set RS_Land = New ADODB.Recordset
RS_Land.Open "select * from tblland", oCon_Svrb, adOpenStatic, adLockReadOnly

Do While Not RS_Land.EOF
    lva = 0
    lmv = 0
    la = 0
    Set RS_Pa = New ADODB.Recordset
    RS_Pa.Open "SELECT tbllandladtl.la_alevel, Sum(tbllandladtl.la_mvalue) AS totmv, Sum(tbllandladtl.la_area) AS tota" & _
        " From tbllandladtl" & _
        " Where (((tbllandladtl.la_lnkctrlno) = " & RS_Land("lnd_ctrlno") & "))" & _
        " GROUP BY tbllandladtl.la_alevel", oCon_Svrb, adOpenStatic, adLockReadOnly
    
    Do While Not RS_Pa.EOF
        lmv = lmv + RS_Pa("totmv")
        la = la + RS_Pa("tota")
        lva = lva + ((Val(RS_Pa("totmv")) * Val(RS_Pa("la_alevel"))) / 100)
        RS_Pa.MoveNext
    Loop
    
    Set RS_Oi = New ADODB.Recordset
    RS_Oi.Open "SELECT tbllandoidtl.oi_alevel, Sum(tbllandoidtl.oi_mvalue) AS totmv" & _
        " From tbllandoidtl" & _
        " Where (((tbllandoidtl.oi_lnkctrlno) = " & RS_Land("lnd_ctrlno") & "))" & _
        " GROUP BY tbllandoidtl.oi_alevel", oCon_Svrb, adOpenStatic, adLockReadOnly
    
    Do While Not RS_Oi.EOF
        lmv = lmv + RS_Oi("totmv")
        lva = lva + ((Val(RS_Oi("totmv")) * Val(RS_Oi("oi_alevel"))) / 100)
        RS_Oi.MoveNext
    Loop
       
    'RS_Land("lnd_avalue") = Nearten(lva)
    'RS_Land("lnd_mvalue") = lmv
    'RS_Land("lnd_area") = la
    'RS_Land.Update
    
    Set RS_LU = New ADODB.Recordset
    RS_LU.Open "UPDATE tblLand SET tblLand.lnd_avalue = " & Nearten(lva) & ", tblLand.lnd_mvalue = " & lmv & ", tblLand.lnd_area = " & la & _
        " WHERE (((tblLand.lnd_ctrlno)=" & RS_Land("lnd_ctrlno") & "))", oCon_Svrb, adOpenStatic, adLockOptimistic
    
    Set RS_LU = Nothing
    
    i = i + 1
    pb_land.Value = i
    RS_Land.MoveNext
Loop

Set RS_LU = Nothing
Set RS_Oi = Nothing
Set RS_Pa = Nothing
Set RS_Land = Nothing

MsgBox "Done!"

End Sub

Private Sub cmd_mach_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_MU As ADODB.Recordset
Dim RS_Pa As ADODB.Recordset
Dim lva, lmv As Currency
Dim i As Long

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT Count(tblmachinery.m_ctrlno) AS tot" & _
    " FROM tblmachinery", oCon_Svrb, adOpenStatic, adLockOptimistic

If Not RS_Land.EOF Then pb_mach.Max = RS_Land("tot")

Set RS_Land = New ADODB.Recordset
RS_Land.Open "select * from tblmachinery", oCon_Svrb, adOpenStatic, adLockReadOnly

Do While Not RS_Land.EOF
    lva = 0
    lmv = 0
    Set RS_Pa = New ADODB.Recordset
    RS_Pa.Open "SELECT tblmachinerypa.mpa_alevel, Sum(tblmachinerypa.mpa_mvalue) AS totmv" & _
        " From tblmachinerypa" & _
        " Where (((tblmachinerypa.mpa_lnkctrlno) = " & RS_Land("m_ctrlno") & "))" & _
        " GROUP BY tblmachinerypa.mpa_alevel", oCon_Svrb, adOpenStatic, adLockReadOnly
    
    Do While Not RS_Pa.EOF
        lmv = lmv + RS_Pa("totmv")
        lva = lva + ((Val(RS_Pa("totmv")) * Val(RS_Pa("mpa_alevel"))) / 100)
        RS_Pa.MoveNext
    Loop
        
    'RS_Land("m_avalue") = Nearten(lva)
    'RS_Land("m_mvalue") = lmv
    'RS_Land.Update
    
    Set RS_MU = New ADODB.Recordset
    RS_MU.Open "UPDATE tblMachinery SET tblMachinery.m_avalue = " & Nearten(lva) & ", tblMachinery.m_mvalue = " & lmv & _
        " WHERE (((tblMachinery.m_ctrlno)=" & RS_Land("m_ctrlno") & "))", oCon_Svrb, adOpenStatic, adLockOptimistic
    
    Set RS_MU = Nothing
    
    i = i + 1
    pb_mach.Value = i
    RS_Land.MoveNext
Loop

Set RS_MU = Nothing
Set RS_Pa = Nothing
Set RS_Land = Nothing

MsgBox "Done!"

End Sub
