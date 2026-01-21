VERSION 5.00
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_assessorreports 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Assessor's Reports"
   ClientHeight    =   2220
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4230
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   4230
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_masterlist 
      Caption         =   "Master List"
      Height          =   360
      Left            =   150
      TabIndex        =   0
      Top             =   165
      Width           =   1050
   End
   Begin XtremeSuiteControls.ProgressBar pb_mlist 
      Height          =   375
      Left            =   1215
      TabIndex        =   1
      Top             =   165
      Width           =   2865
      _Version        =   851970
      _ExtentX        =   5054
      _ExtentY        =   661
      _StockProps     =   93
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
End
Attribute VB_Name = "frm_assessorreports"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmd_masterlist_Click()

Dim xlApp As Excel.Application
Dim xlWB As Excel.Workbook
Dim oSheet As Object
Dim RS_Owners As ADODB.Recordset
Dim RS_Kind As ADODB.Recordset
Dim RS_Child As ADODB.Recordset
Dim lpos, i As Long

Set xlApp = New Excel.Application
xlApp.Visible = False
Set xlWB = xlApp.Workbooks.Open(App.Path & "\Reports.xls")

Set oSheet = xlWB.Worksheets(5)

'get total owners
Set RS_Owners = New ADODB.Recordset
RS_Owners.Open "SELECT Count(tblowner.ownr_ctrlno) AS tot" & _
    " FROM tblowner", oCon_Svrb, adOpenStatic, adLockReadOnly

If Not RS_Owners.EOF Then pb_mlist.Max = RS_Owners("tot")

Set RS_Owners = Nothing

Set RS_Owners = New ADODB.Recordset
RS_Owners.Open "SELECT tblowner.ownr_name, tblowner.ownr_ctrlno" & _
    " From tblowner" & _
    " ORDER BY tblowner.ownr_name", oCon_Svrb, adOpenStatic, adLockReadOnly

i = 1
lpos = 2
Do While Not RS_Owners.EOF
    'get land
    Set RS_Kind = New ADODB.Recordset
    RS_Kind.Open "SELECT tblland.lnd_ctrlno, tblland.lnd_pin, tblland.lnd_arp, tblland.lnd_lot, tblland.lnd_blk, tblland.lnd_area, tblland.lnd_mvalue, tblland.lnd_avalue, tblland.lnd_std, tblland.lnd_yr, tblland.lnd_ownerid, tblland.lnd_status" & _
        " From tblland" & _
        " WHERE (((tblland.lnd_ownerid)=" & RS_Owners("ownr_ctrlno") & ") AND ((tblland.lnd_status)='A'))" & _
        " ORDER BY tblland.lnd_pin, tblland.lnd_arp", oCon_Svrb, adOpenStatic, adLockReadOnly
    
    If Not RS_Kind.EOF Then oSheet.Range("A" & lpos).Value = RS_Owners("ownr_name")
    
    Do While Not RS_Kind.EOF
        'oSheet.Range("A" & lpos).Value = RS_Owners("ownr_name")
        oSheet.Range("B" & lpos).Value = RS_Kind("lnd_pin")
        oSheet.Range("C" & lpos).Value = RS_Kind("lnd_arp")
        oSheet.Range("D" & lpos).Value = RS_Kind("lnd_lot") & ":" & RS_Kind("lnd_blk")
        oSheet.Range("E" & lpos).Value = "Land"
        oSheet.Range("G" & lpos).Value = RS_Kind("lnd_area")
        oSheet.Range("H" & lpos).Value = RS_Kind("lnd_mvalue")
        oSheet.Range("I" & lpos).Value = RS_Kind("lnd_avalue")
        oSheet.Range("J" & lpos).Value = RS_Kind("lnd_std")
        oSheet.Range("K" & lpos).Value = RS_Kind("lnd_yr")
        
        'get appraisal
        Set RS_Child = New ADODB.Recordset
        RS_Child.Open "SELECT Count(tbllandladtl.la_ctrlno) AS tot" & _
            " From tbllandladtl" & _
            " WHERE (((tbllandladtl.la_lnkctrlno)=" & RS_Kind("lnd_ctrlno") & "))", oCon_Svrb, adOpenStatic, adLockReadOnly
        
        If Not RS_Child.EOF Then
            If RS_Child("tot") = 1 Then
                    
            Else
            End If
        End If
        
        lpos = lpos + 1
        pb_mlist.Value = i
        i = i + 1
        RS_Kind.MoveNext
    Loop
    
    Set RS_Kind = Nothing
    
    RS_Owners.MoveNext
Loop

Set RS_Child = Nothing
Set RS_Kind = Nothing
Set RS_Owners = Nothing

DeleteFile "c:\tdn.xls"
Call xlWB.SaveAs("c:\tdn.xls")
xlWB.Application.Quit

Set oSheet = Nothing
Set xlApp = Nothing
Set xlWB = Nothing

Set xlApp = New Excel.Application
xlApp.Visible = True
Set xlWB = xlApp.Workbooks.Open("c:\tdn.xls")
xlWB.Worksheets(5).PrintPreview
xlWB.Application.Quit

Set xlApp = Nothing
Set xlWB = Nothing

End Sub
