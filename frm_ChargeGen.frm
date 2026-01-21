VERSION 5.00
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_ChargeGen 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Charge Generator"
   ClientHeight    =   2175
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   3900
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2175
   ScaleWidth      =   3900
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin XtremeSuiteControls.PushButton cmd_generate 
      Height          =   360
      Left            =   2445
      TabIndex        =   1
      Top             =   120
      Width           =   1275
      _Version        =   851970
      _ExtentX        =   2249
      _ExtentY        =   635
      _StockProps     =   79
      Caption         =   "Generate"
      UseVisualStyle  =   -1  'True
   End
   Begin XtremeSuiteControls.FlatEdit txt_billyear 
      Height          =   360
      Left            =   1065
      TabIndex        =   0
      Top             =   120
      Width           =   1335
      _Version        =   851970
      _ExtentX        =   2355
      _ExtentY        =   635
      _StockProps     =   77
      BackColor       =   -2147483643
      Appearance      =   2
      UseVisualStyle  =   0   'False
   End
   Begin XtremeSuiteControls.ProgressBar pb_land 
      Height          =   285
      Left            =   1065
      TabIndex        =   3
      Top             =   600
      Width           =   2655
      _Version        =   851970
      _ExtentX        =   4683
      _ExtentY        =   503
      _StockProps     =   93
      Scrolling       =   1
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin XtremeSuiteControls.ProgressBar pb_building 
      Height          =   285
      Left            =   1065
      TabIndex        =   5
      Top             =   960
      Width           =   2655
      _Version        =   851970
      _ExtentX        =   4683
      _ExtentY        =   503
      _StockProps     =   93
      Scrolling       =   1
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin XtremeSuiteControls.ProgressBar pb_machinery 
      Height          =   285
      Left            =   1065
      TabIndex        =   6
      Top             =   1320
      Width           =   2655
      _Version        =   851970
      _ExtentX        =   4683
      _ExtentY        =   503
      _StockProps     =   93
      Scrolling       =   1
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin XtremeSuiteControls.ProgressBar pb_advance 
      Height          =   285
      Left            =   1065
      TabIndex        =   9
      Top             =   1680
      Width           =   2655
      _Version        =   851970
      _ExtentX        =   4683
      _ExtentY        =   503
      _StockProps     =   93
      Scrolling       =   1
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Advance"
      Height          =   195
      Left            =   180
      TabIndex        =   10
      Top             =   1740
      Width           =   645
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Machinery"
      Height          =   195
      Left            =   180
      TabIndex        =   8
      Top             =   1365
      Width           =   735
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Building"
      Height          =   195
      Left            =   180
      TabIndex        =   7
      Top             =   990
      Width           =   555
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Land"
      Height          =   195
      Left            =   180
      TabIndex        =   4
      Top             =   630
      Width           =   360
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Billing Year"
      Height          =   195
      Left            =   180
      TabIndex        =   2
      Top             =   195
      Width           =   780
   End
End
Attribute VB_Name = "frm_ChargeGen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_generate_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_Building As ADODB.Recordset
Dim RS_Machinery As ADODB.Recordset
Dim RS_ChargeChk As ADODB.Recordset
Dim RS_Advance As ADODB.Recordset
Dim i As Long

'On Error Resume Next
'Me.Caption = "Processing Land..."

'get total
Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT Count(tblland.lnd_arp) AS tot" & _
    " From tblland" & _
    " WHERE (((tblland.lnd_status)='A') AND ((tblland.lnd_tax)<>0) AND ((tblland.lnd_yr)<='" & txt_billyear.Text & "') AND ((tblland.lnd_avalue)>=1))", oCon_Svrb, adOpenStatic, adLockReadOnly

If Not RS_Land.EOF Then pb_land.Max = RS_Land("tot")

Set RS_Land = Nothing

'process land
Set RS_Land = New ADODB.Recordset
'RS_Land.Open "SELECT tblland.lnd_arp, tblland.lnd_ownerid, Sum(tbllandladtl.la_avalue) AS atot, tblland.lnd_pin, tblland.lnd_blk, tblland.lnd_lot, Sum(tbllandoidtl.oi_avalue) AS atoti" & _
'    " FROM (tblland INNER JOIN tbllandladtl ON tblland.lnd_ctrlno = tbllandladtl.la_lnkctrlno) LEFT JOIN tbllandoidtl ON tblland.lnd_ctrlno = tbllandoidtl.oi_lnkctrlno" & _
'    " WHERE (((tblland.lnd_status)='A') AND ((tblland.lnd_tax)<>0) AND ((tblland.lnd_yr)<='" & txt_billyear.Text & "'))" & _
'    " GROUP BY tblland.lnd_arp, tblland.lnd_ownerid, tblland.lnd_pin, tblland.lnd_blk, tblland.lnd_lot", oCon_Svr, adOpenStatic, adLockReadOnly

'RS_Land.Open "SELECT tblland.lnd_arp, tblland.lnd_ownerid, Sum(tbllandladtl.la_avalue) AS atot, tblland.lnd_pin, tblland.lnd_blk, tblland.lnd_lot, tblland.lnd_ctrlno" & _
'    " FROM tblland INNER JOIN tbllandladtl ON tblland.lnd_ctrlno = tbllandladtl.la_lnkctrlno" & _
'    " WHERE (((tblland.lnd_status)='A') AND ((tblland.lnd_tax)<>0) AND ((tblland.lnd_yr)<='" & txt_billyear.Text & "'))" & _
'    " GROUP BY tblland.lnd_arp, tblland.lnd_ownerid, tblland.lnd_pin, tblland.lnd_blk, tblland.lnd_lot, tblland.lnd_ctrlno", oCon_Svr, adOpenStatic, adLockReadOnly

RS_Land.Open "SELECT tblland.lnd_arp, tblland.lnd_ownerid, tblland.lnd_avalue, tblland.lnd_pin, tblland.lnd_blk, tblland.lnd_lot, tblland.lnd_ctrlno, tblland.lnd_status, tblland.lnd_tax, tblland.lnd_yr" & _
    " From tblland" & _
    " WHERE (((tblland.lnd_avalue)>=1) AND ((tblland.lnd_status)='A') AND ((tblland.lnd_tax)<>0) AND ((tblland.lnd_yr)<='" & txt_billyear.Text & "'))", oCon_Svrb, adOpenStatic, adLockReadOnly

Do While Not RS_Land.EOF
        
    'check if TD is existing
    Set RS_ChargeChk = New ADODB.Recordset
    RS_ChargeChk.Open "SELECT * FROM tblcharges" & _
        " WHERE (((tblcharges.cg_billyear)='" & txt_billyear.Text & "') AND ((tblcharges.cg_arp)='" & RS_Land("lnd_arp") & "'))", oCon_Svrb, adOpenStatic, adLockOptimistic
    
    If RS_ChargeChk.EOF Then
        RS_ChargeChk.AddNew
        RS_ChargeChk("cg_billyear") = txt_billyear.Text
        RS_ChargeChk("cg_pin") = RS_Land("lnd_pin")
        RS_ChargeChk("cg_ownerid") = RS_Land("lnd_ownerid")
        RS_ChargeChk("cg_category") = "Land"
        RS_ChargeChk("cg_arp") = RS_Land("lnd_arp")
        RS_ChargeChk("cg_avalue") = RS_Land("lnd_avalue")
        RS_ChargeChk("cg_amount") = Round(RS_Land("lnd_avalue") * 0.02, 2)
        RS_ChargeChk("cg_runbal") = 0
        RS_ChargeChk("cg_blklot") = "B" & RS_Land("lnd_blk") & " L" & RS_Land("lnd_lot")
        RS_ChargeChk("cg_location") = Get_LandLoc(RS_Land("lnd_pin"))
        RS_ChargeChk.Update
    Else
        If RS_ChargeChk("cg_avalue") <> RS_Land("lnd_avalue") Then
            RS_ChargeChk("cg_amount") = Round(RS_Land("lnd_avalue") * 0.02, 2)
            RS_ChargeChk("cg_avalue") = RS_Land("lnd_avalue")
            RS_ChargeChk.Update
        End If
    End If
    
    Set RS_ChargeChk = Nothing
       
    i = i + 1
    pb_land.Value = i
    RS_Land.MoveNext
Loop

'pb_charge.Value = 0
'Me.Caption = "Processing Building..."

'get total
Set RS_Building = New ADODB.Recordset
RS_Building.Open "SELECT Count(tblbuilding.b_arp) AS tot" & _
    " From tblbuilding" & _
    " WHERE (((tblbuilding.b_avalue)>=1) AND ((tblbuilding.b_status)='A') AND ((tblbuilding.b_tax)<>0) AND ((tblbuilding.b_yr)<='" & txt_billyear.Text & "'))", oCon_Svrb, adOpenStatic, adLockReadOnly

If Not RS_Building.EOF Then pb_building.Max = RS_Building("tot")

Set RS_Building = Nothing

'process building
Set RS_Building = New ADODB.Recordset
'RS_Building.Open "SELECT tblbuilding.b_arp, tblbuilding.b_pin, tblbuilding.b_ownerid, Sum(tblbuildingpa.bpa_avalue) AS atot, Sum(tblbuildingcai.bai_avalue) AS atoti" & _
'    " FROM (tblbuilding INNER JOIN tblbuildingpa ON tblbuilding.b_ctrlno = tblbuildingpa.bpa_lnkctrlno) LEFT JOIN tblbuildingcai ON tblbuilding.b_ctrlno = tblbuildingcai.bai_lnkctrlno" & _
'    " WHERE (((tblbuilding.b_status)='A') AND ((tblbuilding.b_tax)<>0) AND ((tblbuilding.b_yr)<='" & txt_billyear.Text & "'))" & _
'    " GROUP BY tblbuilding.b_arp, tblbuilding.b_pin, tblbuilding.b_ownerid" & _
'    " HAVING (((Sum(tblbuildingpa.bpa_avalue))<>0))", oCon_Svr, adOpenStatic, adLockReadOnly

'RS_Building.Open "SELECT tblbuilding.b_arp, tblbuilding.b_pin, tblbuilding.b_ownerid, Sum(tblbuildingpa.bpa_avalue) AS atot, tblbuilding.b_ctrlno" & _
'    " FROM tblbuilding INNER JOIN tblbuildingpa ON tblbuilding.b_ctrlno = tblbuildingpa.bpa_lnkctrlno" & _
'    " WHERE (((tblbuilding.b_status)='A') AND ((tblbuilding.b_tax)<>0) AND ((tblbuilding.b_yr)<='" & txt_billyear.Text & "'))" & _
'    " GROUP BY tblbuilding.b_arp, tblbuilding.b_pin, tblbuilding.b_ownerid, tblbuilding.b_ctrlno" & _
'    " HAVING (((Sum(tblbuildingpa.bpa_avalue))<>0))", oCon_Svr, adOpenStatic, adLockReadOnly

RS_Building.Open "SELECT tblbuilding.b_arp, tblbuilding.b_ownerid, tblbuilding.b_avalue, tblbuilding.b_pin, tblbuilding.b_ctrlno, tblbuilding.b_status, tblbuilding.b_tax, tblbuilding.b_yr" & _
    " From tblbuilding" & _
    " WHERE (((tblbuilding.b_avalue)>=1) AND ((tblbuilding.b_status)='A') AND ((tblbuilding.b_tax)<>0) AND ((tblbuilding.b_yr)<='" & txt_billyear.Text & "'))", oCon_Svrb, adOpenStatic, adLockReadOnly

i = 0
Do While Not RS_Building.EOF
           
    'check if TD is existing
    Set RS_ChargeChk = New ADODB.Recordset
    RS_ChargeChk.Open "SELECT * FROM tblcharges" & _
        " WHERE (((tblcharges.cg_billyear)='" & txt_billyear.Text & "') AND ((tblcharges.cg_arp)='" & RS_Building("b_arp") & "'))", oCon_Svrb, adOpenStatic, adLockOptimistic
    
    If RS_ChargeChk.EOF Then
        RS_ChargeChk.AddNew
        RS_ChargeChk("cg_billyear") = txt_billyear.Text
        RS_ChargeChk("cg_pin") = RS_Building("b_pin")
        RS_ChargeChk("cg_ownerid") = RS_Building("b_ownerid")
        RS_ChargeChk("cg_category") = "Building"
        RS_ChargeChk("cg_arp") = RS_Building("b_arp")
        RS_ChargeChk("cg_avalue") = RS_Building("b_avalue")
        RS_ChargeChk("cg_amount") = Round(RS_Building("b_avalue") * 0.02, 2)
        RS_ChargeChk("cg_runbal") = 0
        RS_ChargeChk("cg_blklot") = " "
        RS_ChargeChk("cg_location") = Get_BldgLoc(RS_Building("b_pin"))
        RS_ChargeChk.Update
    Else
        If RS_ChargeChk("cg_avalue") <> RS_Building("b_avalue") Then
            RS_ChargeChk("cg_amount") = Round(RS_Building("b_avalue") * 0.02, 2)
            RS_ChargeChk("cg_avalue") = RS_Building("b_avalue")
            RS_ChargeChk.Update
        End If
    End If
    
    Set RS_ChargeChk = Nothing
    
    i = i + 1
    pb_building.Value = i
    RS_Building.MoveNext
Loop

'pb_charge.Value = 0
'Me.Caption = "Processing Machinery..."

'get total machinery
Set RS_Machinery = New ADODB.Recordset
RS_Machinery.Open "SELECT Count(tblmachinery.m_arp) AS tot" & _
    " From tblmachinery" & _
    " WHERE (((tblmachinery.m_avalue)>=1) AND ((tblmachinery.m_status)='A') AND ((tblmachinery.m_tax)<>0) AND ((tblmachinery.m_yr)<='" & txt_billyear.Text & "'))", oCon_Svrb, adOpenStatic, adLockReadOnly

If Not RS_Machinery.EOF Then pb_machinery.Max = RS_Machinery("tot")

'process machinery
Set RS_Machinery = New ADODB.Recordset
'RS_Machinery.Open "SELECT tblmachinery.m_arp, Sum(tblmachineryPA.mpa_avalue) AS atot, tblmachinery.m_pin, tblowner.ownr_ctrlno" & _
'    " FROM (tblmachinery INNER JOIN machineryPA ON tblmachinery.m_ctrlno = machineryPA.mpa_lnkctrlno) INNER JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
'    " WHERE (((tblmachinery.m_tax)<>0) AND ((tblmachinery.m_yr)<='" & txt_billyear.Text & "'))" & _
'    " GROUP BY tblmachinery.m_arp, tblmachinery.m_pin, tblowner.ownr_ctrlno" & _
'    " HAVING (((Sum(machineryPA.mpa_avalue))<>0))", oCon_Svr, adOpenStatic, adLockReadOnly

RS_Machinery.Open "SELECT tblmachinery.m_arp, tblmachinery.m_avalue, tblmachinery.m_status, tblmachinery.m_tax, tblmachinery.m_yr, tblmachinery.m_pin, tblmachinery.m_ctrlno, tblowner.ownr_ctrlno" & _
    " FROM tblmachinery LEFT JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
    " WHERE (((tblmachinery.m_avalue)>=1) AND ((tblmachinery.m_status)='A') AND ((tblmachinery.m_tax)<>0) AND ((tblmachinery.m_yr)<='" & txt_billyear.Text & "'))", oCon_Svrb, adOpenStatic, adLockReadOnly

i = 0
Do While Not RS_Machinery.EOF
    
    'check if TD is existing
    Set RS_ChargeChk = New ADODB.Recordset
    RS_ChargeChk.Open "SELECT * FROM tblcharges" & _
        " WHERE (((tblcharges.cg_billyear)='" & txt_billyear.Text & "') AND ((tblcharges.cg_arp)='" & RS_Machinery("m_arp") & "'))", oCon_Svrb, adOpenStatic, adLockOptimistic
    
    If RS_ChargeChk.EOF Then
        RS_ChargeChk.AddNew
        RS_ChargeChk("cg_billyear") = txt_billyear.Text
        RS_ChargeChk("cg_pin") = RS_Machinery("m_pin")
        RS_ChargeChk("cg_ownerid") = RS_Machinery("ownr_ctrlno")
        RS_ChargeChk("cg_category") = "Machinery"
        RS_ChargeChk("cg_arp") = RS_Machinery("m_arp")
        RS_ChargeChk("cg_avalue") = RS_Machinery("m_avalue")
        RS_ChargeChk("cg_amount") = Round(RS_Machinery("m_avalue") * 0.02, 2)
        RS_ChargeChk("cg_runbal") = 0
        RS_ChargeChk("cg_blklot") = " "
        RS_ChargeChk("cg_location") = Get_MacLoc(RS_Machinery("m_pin"))
        RS_ChargeChk.Update
    Else
        If RS_ChargeChk("cg_avalue") <> RS_Machinery("m_avalue") Then
            RS_ChargeChk("cg_amount") = Round(RS_Machinery("m_avalue") * 0.02, 2)
            RS_ChargeChk("cg_avalue") = RS_Machinery("m_avalue")
            RS_ChargeChk.Update
        End If
    End If
    
    Set RS_ChargeChk = Nothing
    
    i = i + 1
    pb_machinery.Value = i
    RS_Machinery.MoveNext
Loop

'update charges runbal to 0
Set RS_Advance = New ADODB.Recordset
RS_Advance.Open "UPDATE tblcharges SET tblcharges.cg_runbal = 0" & _
    " WHERE (((tblcharges.cg_billyear)='" & txt_billyear.Text & "'))", oCon_Svrb, adOpenStatic, adLockOptimistic

Set RS_Advance = Nothing

'get total advance payment
Set RS_Advance = New ADODB.Recordset
RS_Advance.Open "SELECT Count(tblpmtdtl.pdl_td) AS tot" & _
    " FROM tblpmthdr INNER JOIN tblpmtdtl ON tblpmthdr.phd_orno = tblpmtdtl.pdl_orno" & _
    " WHERE (((tblpmthdr.phd_status)='A') AND ((tblpmtdtl.pdl_year)='" & txt_billyear.Text & "'))", oCon_Svrb, adOpenStatic, adLockReadOnly

If Not RS_Advance.EOF Then pb_advance.Max = IIf(IsNull(RS_Advance("tot")), 0, RS_Advance("tot"))

Set RS_Advance = Nothing

Set RS_ChargeChk = Nothing

'process advance payment
Set RS_Advance = New ADODB.Recordset
RS_Advance.Open "SELECT tblpmtdtl.pdl_year, tblpmtdtl.pdl_td, Sum(tblpmtdtl.pdl_amount) AS tot" & _
    " FROM tblpmthdr INNER JOIN tblpmtdtl ON tblpmthdr.phd_orno = tblpmtdtl.pdl_orno" & _
    " WHERE (((tblpmthdr.phd_status)='A'))" & _
    " GROUP BY tblpmtdtl.pdl_year, tblpmtdtl.pdl_td" & _
    " HAVING (((tblpmtdtl.pdl_year)='" & txt_billyear.Text & "'))", oCon_Svrb, adOpenStatic, adLockReadOnly

i = 1
Do While Not RS_Advance.EOF
    pb_advance.Value = i
    
    Set RS_ChargeChk = New ADODB.Recordset
    RS_ChargeChk.Open "UPDATE tblcharges SET tblcharges.cg_runbal = " & RS_Advance("tot") & _
        " WHERE (((tblcharges.cg_arp)='" & RS_Advance("pdl_td") & "') AND ((tblcharges.cg_billyear)='" & txt_billyear.Text & "'))", oCon_Svrb, adOpenStatic, adLockOptimistic
    
    Set RS_ChargeChk = Nothing
    
    i = i + 1
    RS_Advance.MoveNext
Loop

Set RS_ChargeChk = Nothing
Set RS_Machinery = Nothing
Set RS_Land = Nothing
Set RS_Building = Nothing
Set RS_Advance = Nothing

'pb_charge.Value = 0
'Me.Caption = "Charge Generator"

MsgBox "Done!", vbInformation + vbOKOnly

End Sub

Private Function Get_LandLoc(pPin As String) As String

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(pPin, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(pPin, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(pPin, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    Get_LandLoc = RS_Loc("brgy_desc")
End If

Set RS_Loc = Nothing

End Function

Private Function Get_BldgLoc(pPin As String) As String

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(pPin, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(pPin, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(pPin, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    Get_BldgLoc = RS_Loc("brgy_desc")
End If

Set RS_Loc = Nothing

End Function

Private Function Get_MacLoc(pPin As String) As String

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(pPin, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(pPin, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(pPin, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    Get_MacLoc = RS_Loc("brgy_desc")
End If

Set RS_Loc = Nothing

End Function

Private Sub Form_Load()

'get current year
txt_billyear.Text = Year(Now())

End Sub
