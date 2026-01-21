VERSION 5.00
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_calcverify 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Verify Computations"
   ClientHeight    =   2040
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4575
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2040
   ScaleWidth      =   4575
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_machinery 
      Caption         =   "MACHINERY"
      Height          =   495
      Left            =   135
      TabIndex        =   2
      Top             =   1305
      Width           =   1305
   End
   Begin VB.CommandButton cmd_building 
      Caption         =   "BUILDING"
      Height          =   495
      Left            =   135
      TabIndex        =   1
      Top             =   765
      Width           =   1305
   End
   Begin VB.CommandButton cmd_land 
      Caption         =   "LAND"
      Height          =   495
      Left            =   135
      TabIndex        =   0
      Top             =   225
      Width           =   1305
   End
   Begin XtremeSuiteControls.ProgressBar pb_land 
      Height          =   480
      Left            =   1500
      TabIndex        =   3
      Top             =   225
      Width           =   2955
      _Version        =   851970
      _ExtentX        =   5212
      _ExtentY        =   847
      _StockProps     =   93
      Scrolling       =   1
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin XtremeSuiteControls.ProgressBar pb_building 
      Height          =   480
      Left            =   1500
      TabIndex        =   4
      Top             =   765
      Width           =   2955
      _Version        =   851970
      _ExtentX        =   5212
      _ExtentY        =   847
      _StockProps     =   93
      Scrolling       =   1
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin XtremeSuiteControls.ProgressBar pb_machinery 
      Height          =   480
      Left            =   1500
      TabIndex        =   5
      Top             =   1305
      Width           =   2955
      _Version        =   851970
      _ExtentX        =   5212
      _ExtentY        =   847
      _StockProps     =   93
      Scrolling       =   1
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
End
Attribute VB_Name = "frm_calcverify"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd_Land_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_Class As ADODB.Recordset
Dim harea, lbmvalue, lvadj, lmvalue, lavalue As Double
Dim i As Long

'get land total
Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT Count(tbllandladtl.la_ctrlno) AS tot" & _
    " FROM tbllandladtl", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Land.EOF Then pb_land.Max = RS_Land("tot")

Set RS_Land = Nothing

'get land improvements total
Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT Count(tbllandoidtl.oi_ctrlno) AS tot" & _
    " FROM tbllandoidtl", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Land.EOF Then pb_land.Max = pb_land.Max + RS_Land("tot")

Set RS_Land = Nothing

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT * FROM tbllandladtl", oCon_Svr, adOpenStatic, adLockOptimistic

i = 1
Do While Not RS_Land.EOF
    harea = 0
    lbmvalue = 0
    lvadj = 0
    lmvalue = 0
    lavalue = 0

    'check if sq or hec
    Set RS_Class = New ADODB.Recordset
    RS_Class.Open "SELECT tblclassification.c_desc, tblclassification.c_measure" & _
        " From tblclassification" & _
        " WHERE (((tblclassification.c_desc)='" & RS_Land("la_class") & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
    
    If Not RS_Class.EOF Then
        If RS_Class("c_measure") = "H" Then
            harea = (RS_Land("la_area") / 10000)
        Else
            harea = RS_Land("la_area")
        End If
        
        If RS_Land("la_corner") = "Yes" Then
            lbmvalue = Round(harea * RS_Land("la_uvalue"), 2)
            lbmvalue = lbmvalue + (lbmvalue * (RS_Land("la_alevel") / 100))
        Else
            lbmvalue = Round(harea * RS_Land("la_uvalue"), 2)
        End If
        
        lvadj = Round(lbmvalue * (RS_Land("la_padj") / 100), 2)
        lmvalue = Round(lbmvalue - lvadj, 2)
        lavalue = Round(lmvalue * (RS_Land("la_alevel") / 100), 2)
        
        RS_Land("la_bmarketvalue") = lbmvalue
        RS_Land("la_vadj") = lvadj
        RS_Land("la_mvalue") = lmvalue
        RS_Land("la_avalue") = lavalue
        RS_Land.Update
    End If
    
    Set RS_Class = Nothing
    
    pb_land.Value = i
    i = i + 1
    RS_Land.MoveNext
Loop

Set RS_Land = Nothing

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT * FROM tbllandoidtl", oCon_Svr, adOpenStatic, adLockOptimistic

Do While Not RS_Land.EOF
    harea = 0
    lbmvalue = 0
    lvadj = 0
    lmvalue = 0
    lavalue = 0
    harea = RS_Land("oi_total")
    lbmvalue = Round(harea * RS_Land("oi_uvalue"), 2)
    lvadj = Round(lbmvalue * (RS_Land("oi_padj") / 100), 2)
    lmvalue = Round(lbmvalue - lvadj, 2)
    lavalue = Round(lmvalue * (RS_Land("oi_alevel") / 100), 2)
        
    RS_Land("oi_bmarketvalue") = lbmvalue
    RS_Land("oi_vadj") = lvadj
    RS_Land("oi_mvalue") = lmvalue
    RS_Land("oi_avalue") = lavalue
    RS_Land.Update
    
    pb_land.Value = i
    i = i + 1
    RS_Land.MoveNext
Loop

Set RS_Land = Nothing

MsgBox "Done!", vbInformation + vbOKOnly, "Warning!"

End Sub
