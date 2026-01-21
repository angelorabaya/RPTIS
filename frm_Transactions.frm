VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{A8E5842E-102B-4289-9D57-3B3F5B5E15D3}#13.2#0"; "Codejock.Controls.v13.2.1.ocx"
Begin VB.Form frm_Transactions 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Transactions Module"
   ClientHeight    =   8010
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8010
   ScaleWidth      =   10560
   StartUpPosition =   2  'CenterScreen
   Begin XtremeSuiteControls.FlatEdit txt_TD 
      Height          =   330
      Left            =   195
      TabIndex        =   17
      Top             =   7425
      Width           =   7380
      _Version        =   851970
      _ExtentX        =   13017
      _ExtentY        =   582
      _StockProps     =   77
      ForeColor       =   65535
      BackColor       =   8388608
      BackColor       =   8388608
      Locked          =   -1  'True
      Appearance      =   6
      UseVisualStyle  =   0   'False
   End
   Begin VB.CommandButton cmd_review 
      Caption         =   "Review"
      Height          =   315
      Left            =   9300
      TabIndex        =   16
      Top             =   7425
      Width           =   1035
   End
   Begin VB.CommandButton cmd_cdel 
      Caption         =   "Delete Transaction"
      Height          =   315
      Left            =   7725
      TabIndex        =   15
      Top             =   7425
      Width           =   1575
   End
   Begin VB.CommandButton cmd_pdel 
      Caption         =   "&Delete Request"
      Height          =   300
      Left            =   7725
      TabIndex        =   14
      Top             =   4110
      Width           =   1305
   End
   Begin VB.CommandButton cmd_pcheck 
      Caption         =   "Check List"
      Height          =   300
      Left            =   9030
      TabIndex        =   13
      Top             =   4110
      Width           =   1305
   End
   Begin VB.CommandButton cmd_add 
      Caption         =   "&Add Request"
      Height          =   315
      Left            =   5910
      TabIndex        =   8
      Top             =   1680
      Width           =   1305
   End
   Begin VB.ComboBox cmb_tcode 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frm_Transactions.frx":0000
      Left            =   1560
      List            =   "frm_Transactions.frx":0002
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1335
      Width           =   5670
   End
   Begin VB.TextBox txt_contact 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   1560
      TabIndex        =   6
      Top             =   945
      Width           =   5655
   End
   Begin VB.TextBox txt_name 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   1560
      TabIndex        =   5
      Top             =   570
      Width           =   5655
   End
   Begin MSMask.MaskEdBox txt_date 
      Height          =   330
      Left            =   1560
      TabIndex        =   4
      Top             =   180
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
      Height          =   1830
      Left            =   210
      TabIndex        =   9
      Top             =   2280
      Width           =   10125
      _ExtentX        =   17859
      _ExtentY        =   3228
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
      Height          =   2730
      Left            =   210
      TabIndex        =   11
      Top             =   4695
      Width           =   10125
      _ExtentX        =   17859
      _ExtentY        =   4815
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label Label5 
      BackColor       =   &H00800000&
      Caption         =   "Completed Request(s)"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   210
      TabIndex        =   12
      Top             =   4470
      Width           =   10125
   End
   Begin VB.Label Label20 
      BackColor       =   &H00800000&
      Caption         =   "Pending Request(s)"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   210
      TabIndex        =   10
      Top             =   2055
      Width           =   10125
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Transaction Code"
      Height          =   195
      Left            =   210
      TabIndex        =   3
      Top             =   1380
      Width           =   1260
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Contact No."
      Height          =   195
      Left            =   210
      TabIndex        =   2
      Top             =   990
      Width           =   855
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Name"
      Height          =   195
      Left            =   210
      TabIndex        =   1
      Top             =   615
      Width           =   420
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   195
      Left            =   210
      TabIndex        =   0
      Top             =   240
      Width           =   345
   End
End
Attribute VB_Name = "frm_Transactions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmb_tcode_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmd_add_Click()

Dim RS_Tran As ADODB.Recordset

If txt_date.Text <> "__/__/____" And txt_name.Text <> "" And cmb_tcode.Text <> "" Then

    Set RS_Tran = New ADODB.Recordset
    RS_Tran.Open "SELECT * FROM tbltransactions" & _
        " WHERE (((tbltransactions.tran_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    RS_Tran.AddNew
    RS_Tran("tran_date") = txt_date.Text
    RS_Tran("tran_name") = txt_name.Text
    RS_Tran("tran_contact") = txt_contact.Text
    
    Select Case cmb_tcode.Text
        Case "Subdivision (SD)"
            RS_Tran("tran_code") = "SD"
        Case "Consolidation (CS)"
            RS_Tran("tran_code") = "CS"
        Case "Discovery / New Declaration (DC)"
            RS_Tran("tran_code") = "DC"
        Case "Reassessment due to Physical Change (PC)"
            RS_Tran("tran_code") = "PC"
        Case "Reassessment due to Physical Change / Demolished (PCD)"
            RS_Tran("tran_code") = "PC"
        Case "Reassessment due to Dispute in Assessed Value (DP)"
            RS_Tran("tran_code") = "DP"
        Case "Reassessment due to Partial Destruction of Property (DT)"
            RS_Tran("tran_code") = "DT"
        Case "Transfer (TRT)"
            RS_Tran("tran_code") = "TRT"
        Case "Segregation (TRS)"
            RS_Tran("tran_code") = "TRS"
        Case "Reclassification (RC)"
            RS_Tran("tran_code") = "RC"
        Case "General Revision (GR)"
            RS_Tran("tran_code") = "GR"
        Case "Special Projects (SP)"
            RS_Tran("tran_code") = "SP"
    End Select
    
    RS_Tran("tran_desc") = cmb_tcode.Text
    RS_Tran("tran_status") = "P"
    RS_Tran.Update
    
    'clear fields
    txt_date.Text = Format(Now(), "mm/dd/yyyy")
    txt_name.Text = ""
    txt_contact.Text = ""
    'cmb_tcode.Text = ""
    txt_date.SetFocus
Else
    MsgBox "Invalid Entries!", vbCritical + vbOKOnly, "Warning!"
    txt_date.SetFocus
End If

Set RS_Tran = Nothing

'Call Populate_Pending
Call Populate_Pending

End Sub

Private Sub cmd_cdel_Click()

Dim RS_Tran As ADODB.Recordset
Dim RS_Del As ADODB.Recordset
Dim ans As Long

If fg_Done.TextMatrix(1, 1) <> "" Then
    ans = MsgBox("Delete selected transaction?", vbCritical + vbOKCancel, "Warning!")

    If ans = 1 Then
        'delete new assigned pins
        Set RS_Tran = New ADODB.Recordset
        RS_Tran.Open "SELECT *" & _
            " From tbltrannew" & _
            " WHERE (((tbltrannew.tn_lnkctrlno)=" & fg_Done.TextMatrix(fg_Done.Row, 6) & "))", oCon_Svr, adOpenStatic, adLockReadOnly
        
        Do While Not RS_Tran.EOF
            If RS_Tran("tn_category") = "Land" Then
                Set RS_Del = New ADODB.Recordset
                RS_Del.Open "DELETE FROM tblland" & _
                    " WHERE (((tblland.lnd_pin)='" & RS_Tran("tn_pin") & "') AND ((tblland.lnd_arp)='" & RS_Tran("tn_td") & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            End If
            If RS_Tran("tn_category") = "Building" Then
                Set RS_Del = New ADODB.Recordset
                RS_Del.Open "DELETE FROM tblbuilding" & _
                    " WHERE (((tblbuilding.b_pin)='" & RS_Tran("tn_pin") & "') AND ((tblbuilding.b_arp)='" & RS_Tran("tn_td") & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            End If
            If RS_Tran("tn_category") = "Machinery" Then
                Set RS_Del = New ADODB.Recordset
                RS_Del.Open "DELETE FROM tblmachinery" & _
                    " WHERE (((tblmachinery.m_pin)='" & RS_Tran("tn_pin") & "') AND ((tblmachinery.m_arp)='" & RS_Tran("tn_td") & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            End If
            
            RS_Tran.MoveNext
        Loop
        
        Set RS_Del = Nothing
        Set RS_Tran = Nothing
        
        'activate old pin
        Set RS_Tran = New ADODB.Recordset
        RS_Tran.Open "SELECT tbltranold.to_lnkctrlno, tbltranold.to_category, tbltranold.to_pin, tbltranold.to_td" & _
            " From tbltranold" & _
            " WHERE (((tbltranold.to_lnkctrlno)=" & fg_Done.TextMatrix(fg_Done.Row, 6) & "))", oCon_Svr, adOpenStatic, adLockReadOnly
        
        Do While Not RS_Tran.EOF
            If RS_Tran("to_category") = "Land" Then
                Set RS_Del = New ADODB.Recordset
                RS_Del.Open "UPDATE tblland SET tblland.lnd_status = 'A'" & _
                    " WHERE (((tblland.lnd_pin)='" & RS_Tran("to_pin") & "') AND ((tblland.lnd_arp)='" & RS_Tran("to_td") & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            End If
            If RS_Tran("to_category") = "Building" Then
                Set RS_Del = New ADODB.Recordset
                RS_Del.Open "UPDATE tblbuilding SET tblbuilding.b_status = 'A'" & _
                    " WHERE (((tblbuilding.b_pin)='" & RS_Tran("to_pin") & "') AND ((tblbuilding.b_arp)='" & RS_Tran("to_td") & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            End If
            If RS_Tran("to_category") = "Machinery" Then
                Set RS_Del = New ADODB.Recordset
                RS_Del.Open "UPDATE tblmachinery SET tblmachinery.m_status = 'A'" & _
                    " WHERE (((tblmachinery.m_pin)='" & RS_Tran("to_pin") & "') AND ((tblmachinery.m_arp)='" & RS_Tran("to_td") & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
            End If
            
            RS_Tran.MoveNext
        Loop
        
        Set RS_Del = Nothing
        Set RS_Tran = Nothing
        
        'delete transaction
        Set RS_Tran = New ADODB.Recordset
        RS_Tran.Open "DELETE FROM tbltransactions" & _
            " WHERE (((tbltransactions.tran_ctrlno)=" & fg_Done.TextMatrix(fg_Done.Row, 6) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
        
        Set RS_Tran = Nothing
    End If
    
    'Call Populate_Done
    Call Populate_Done
Else
    MsgBox "Nothing to process!", vbCritical + vbOKOnly, "Warning!"
End If

Set RS_Tran = Nothing

End Sub

Private Sub cmd_pcheck_Click()

If fg_Pending.TextMatrix(1, 1) <> "" Then

    frm_TransSub.Show 0, Me

    frm_TransSub.pCtrlno = fg_Pending.TextMatrix(fg_Pending.Row, 6)
    frm_TransSub.pCode = fg_Pending.TextMatrix(fg_Pending.Row, 4)

    Select Case fg_Pending.TextMatrix(fg_Pending.Row, 4)
        Case "SD"
            frm_TransSub.Caption = "SD - Subdivision"
            frm_TransSub.frame_subdivision.Visible = True
        Case "CS"
            frm_TransSub.Caption = "CS - Consolidation"
            frm_TransSub.frame_consolidation.Visible = True
        Case "DC"
            frm_TransSub.Caption = "DC - Discovery / New Declaration"
            frm_TransSub.frame_discovery.Visible = True
            frm_TransSub.cmd_newadd.Enabled = True
            frm_TransSub.cmd_ndel.Enabled = True
        Case "PC"
            If Right(fg_Pending.TextMatrix(fg_Pending.Row, 5), 5) = "(PCD)" Then
                frm_TransSub.Caption = "Reassessment due to Physical Change / Demolished (PCD)"
                frm_TransSub.frame_discovery.Visible = True
                frm_TransSub.cmd_oldadd.Enabled = True
                frm_TransSub.cmd_odel.Enabled = True
            Else
                frm_TransSub.Caption = "PC - Reassessment due to Physical Change"
                frm_TransSub.frame_reassessment.Visible = True
            End If
        Case "DP"
            frm_TransSub.Caption = "DP - Reassessment due to Dispute in Assessed Value"
            frm_TransSub.frame_reassessment.Visible = True
        Case "DT"
            frm_TransSub.Caption = "DT - Reassessment due to Partial Destruction"
            frm_TransSub.frame_reassessment.Visible = True
        Case "TRT"
            frm_TransSub.Caption = "TRT - Transfer"
            frm_TransSub.frame_transfer.Visible = True
        Case "TRS"
            frm_TransSub.Caption = "TRS - Segregation"
            frm_TransSub.frame_segregation.Visible = True
        Case "RC"
            frm_TransSub.Caption = "RC - Reclassification"
            frm_TransSub.frame_reclassification.Visible = True
        Case "GR"
            frm_TransSub.Caption = "GR - General Revision"
        Case "SP"
            frm_TransSub.Caption = "SP - Special Projects"
    End Select

Else
    MsgBox "Nothing to process!", vbCritical + vbOKOnly, "Warning!"
End If

End Sub

Private Sub cmd_pdel_Click()

Dim RS_Tran As ADODB.Recordset
Dim ans As Long

If fg_Pending.TextMatrix(1, 1) <> "" Then
    ans = MsgBox("Delete selected record?", vbCritical + vbOKCancel, "Warning!")

    If ans = 1 Then
        Set RS_Tran = New ADODB.Recordset
        RS_Tran.Open "DELETE FROM tbltransactions" & _
            " WHERE (((tbltransactions.tran_ctrlno)=" & fg_Pending.TextMatrix(fg_Pending.Row, 6) & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    End If

    'Call Populate_Pending
    Call Populate_Pending
Else
    MsgBox "Nothing to process!", vbCritical + vbOKOnly, "Warning!"
End If

Set RS_Tran = Nothing

End Sub

Private Sub cmd_review_Click()

If fg_Done.TextMatrix(1, 1) <> "" Then
    frm_TranReview.Show 0, Me
Else
    MsgBox "Nothing to process!", vbCritical + vbOKOnly, "Warning!"
End If

End Sub

Private Sub fg_Done_SelChange()

Dim RS_Trans As ADODB.Recordset
Dim lold, lnew As String

    If fg_Done.TextMatrix(fg_Done.Row, 1) <> "" Then
        Set RS_Trans = New ADODB.Recordset
        RS_Trans.Open "SELECT tbltransactions.tran_ctrlno, tbltranold.to_td" & _
            " FROM tbltransactions INNER JOIN tbltranold ON tbltransactions.tran_ctrlno = tbltranold.to_lnkctrlno" & _
            " WHERE (((tbltransactions.tran_ctrlno)=" & fg_Done.TextMatrix(fg_Done.Row, 6) & "))", oCon_Svr, adOpenStatic, adLockReadOnly
        
        Do While Not RS_Trans.EOF
            lold = lold & "/" & RS_Trans("to_td")
            RS_Trans.MoveNext
        Loop
        
        Set RS_Trans = New ADODB.Recordset
        RS_Trans.Open "SELECT tbltransactions.tran_ctrlno, tbltrannew.tn_td" & _
            " FROM tbltransactions INNER JOIN tbltrannew ON tbltransactions.tran_ctrlno = tbltrannew.tn_lnkctrlno" & _
            " WHERE (((tbltransactions.tran_ctrlno)=" & fg_Done.TextMatrix(fg_Done.Row, 6) & "))", oCon_Svr, adOpenStatic, adLockReadOnly
        
        Do While Not RS_Trans.EOF
            lnew = lnew & "/" & RS_Trans("tn_td")
            RS_Trans.MoveNext
        Loop
        
        If lold <> "" Then
            lold = Right(lold, Len(lold) - 1)
        End If
        If lnew <> "" Then
            lnew = Right(lnew, Len(lnew) - 1)
        End If
        
        txt_td.Text = "Old: " & lold & " New: " & lnew
    End If

Set RS_Trans = Nothing

End Sub

Private Sub Form_Load()
    txt_date.Text = Format(Now(), "mm/dd/yyyy")
    
    'add transaction desc
    cmb_tcode.AddItem "Subdivision (SD)"
    cmb_tcode.AddItem "Consolidation (CS)"
    cmb_tcode.AddItem "Discovery / New Declaration (DC)"
    cmb_tcode.AddItem "Reassessment due to Physical Change (PC)"
    cmb_tcode.AddItem "Reassessment due to Physical Change / Demolished (PCD)"
    cmb_tcode.AddItem "Reassessment due to Dispute in Assessed Value (DP)"
    cmb_tcode.AddItem "Reassessment due to Partial Destruction of Property (DT)"
    cmb_tcode.AddItem "Transfer (TRT)"
    cmb_tcode.AddItem "Segregation (TRS)"
    cmb_tcode.AddItem "Reclassification (RC)"
    'cmb_tcode.AddItem "General Revision (GR)"
    cmb_tcode.AddItem "Special Projects (SP)"
    
    Call Populate_Pending
    Call Populate_Done
    
End Sub

Private Sub Get_PInit()

fg_Pending.Clear
fg_Pending.Rows = 2
fg_Pending.Cols = 7

fg_Pending.ColWidth(0) = 200
fg_Pending.ColWidth(1) = 1000
fg_Pending.ColWidth(2) = 2500
fg_Pending.ColWidth(3) = 2000
fg_Pending.ColWidth(4) = 1000
fg_Pending.ColWidth(5) = 4000
fg_Pending.ColWidth(6) = 1000

fg_Pending.TextMatrix(0, 1) = "Date"
fg_Pending.TextMatrix(0, 2) = "Name"
fg_Pending.TextMatrix(0, 3) = "Contact No."
fg_Pending.TextMatrix(0, 4) = "T-Code"
fg_Pending.TextMatrix(0, 5) = "Transaction"
fg_Pending.TextMatrix(0, 6) = "Control"

End Sub

Private Sub Get_PUpdate()

fg_Pending.ColWidth(0) = 200
fg_Pending.ColWidth(1) = 1000
fg_Pending.ColWidth(2) = 2500
fg_Pending.ColWidth(3) = 2000
fg_Pending.ColWidth(4) = 1000
fg_Pending.ColWidth(5) = 4000
fg_Pending.ColWidth(6) = 1000

fg_Pending.TextMatrix(0, 1) = "Date"
fg_Pending.TextMatrix(0, 2) = "Name"
fg_Pending.TextMatrix(0, 3) = "Contact No."
fg_Pending.TextMatrix(0, 4) = "T-Code"
fg_Pending.TextMatrix(0, 5) = "Transaction"
fg_Pending.TextMatrix(0, 6) = "Control"

End Sub

Private Sub Get_CInit()

fg_Done.Clear
fg_Done.Rows = 2
fg_Done.Cols = 7

fg_Done.ColWidth(0) = 200
fg_Done.ColWidth(1) = 1000
fg_Done.ColWidth(2) = 2500
fg_Done.ColWidth(3) = 2000
fg_Done.ColWidth(4) = 1000
fg_Done.ColWidth(5) = 4000
fg_Done.ColWidth(6) = 1000

fg_Done.TextMatrix(0, 1) = "Date"
fg_Done.TextMatrix(0, 2) = "Name"
fg_Done.TextMatrix(0, 3) = "Contact No."
fg_Done.TextMatrix(0, 4) = "T-Code"
fg_Done.TextMatrix(0, 5) = "Transaction"
fg_Done.TextMatrix(0, 6) = "Control"

End Sub

Private Sub Get_CUpdate()

fg_Done.ColWidth(0) = 200
fg_Done.ColWidth(1) = 1000
fg_Done.ColWidth(2) = 2500
fg_Done.ColWidth(3) = 2000
fg_Done.ColWidth(4) = 1000
fg_Done.ColWidth(5) = 4000
fg_Done.ColWidth(6) = 1000

fg_Done.TextMatrix(0, 1) = "Date"
fg_Done.TextMatrix(0, 2) = "Name"
fg_Done.TextMatrix(0, 3) = "Contact No."
fg_Done.TextMatrix(0, 4) = "T-Code"
fg_Done.TextMatrix(0, 5) = "Transaction"
fg_Done.TextMatrix(0, 6) = "Control"

End Sub

Public Sub Populate_Pending()

Dim RS_Pending As ADODB.Recordset

Set RS_Pending = New ADODB.Recordset
RS_Pending.Open "SELECT DATE(tbltransactions.tran_date) as tdate, tbltransactions.tran_name, tbltransactions.tran_contact, tbltransactions.tran_code, tbltransactions.tran_desc,tbltransactions.tran_ctrlno" & _
    " From tbltransactions" & _
    " WHERE (((tbltransactions.tran_status)='P'))" & _
    " ORDER BY tbltransactions.tran_date DESC", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Pending.EOF Then
    Set fg_Pending.DataSource = RS_Pending
    Call Get_PUpdate
Else
    Call Get_PInit
End If

Set RS_Pending = Nothing

End Sub

Public Sub Populate_Done()

Dim RS_Pending As ADODB.Recordset

Set RS_Pending = New ADODB.Recordset
RS_Pending.Open "SELECT DATE(tbltransactions.tran_date) as tdate, tbltransactions.tran_name, tbltransactions.tran_contact, tbltransactions.tran_code, tbltransactions.tran_desc,tbltransactions.tran_ctrlno" & _
    " From tbltransactions" & _
    " WHERE (((tbltransactions.tran_status)='D'))" & _
    " ORDER BY tbltransactions.tran_date DESC", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Pending.EOF Then
    Set fg_Done.DataSource = RS_Pending
    Call Get_CUpdate
Else
    Call Get_CInit
End If

Set RS_Pending = Nothing

End Sub

Private Sub txt_contact_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_date_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_name_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

