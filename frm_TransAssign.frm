VERSION 5.00
Begin VB.Form frm_TransAssign 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Assignment of PIN/TD"
   ClientHeight    =   2385
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4530
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2385
   ScaleWidth      =   4530
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_add 
      Caption         =   "Add"
      Height          =   345
      Left            =   3135
      TabIndex        =   4
      Top             =   1830
      Width           =   1140
   End
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   1995
      TabIndex        =   5
      Top             =   1830
      Width           =   1140
   End
   Begin VB.ComboBox cmb_class 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      ItemData        =   "frm_TransAssign.frx":0000
      Left            =   1200
      List            =   "frm_TransAssign.frx":000D
      TabIndex        =   0
      Top             =   180
      Width           =   3075
   End
   Begin VB.TextBox txt_tcode 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1200
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   1380
      Width           =   3075
   End
   Begin VB.TextBox txt_td 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1200
      TabIndex        =   2
      Top             =   990
      Width           =   3075
   End
   Begin VB.TextBox txt_pin 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1200
      TabIndex        =   1
      Top             =   615
      Width           =   3075
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Kind"
      Height          =   195
      Left            =   240
      TabIndex        =   9
      Top             =   255
      Width           =   315
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "T-Code"
      Height          =   195
      Left            =   240
      TabIndex        =   8
      Top             =   1440
      Width           =   525
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "TD"
      Height          =   195
      Left            =   240
      TabIndex        =   7
      Top             =   1050
      Width           =   225
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "PIN"
      Height          =   195
      Left            =   240
      TabIndex        =   6
      Top             =   675
      Width           =   270
   End
End
Attribute VB_Name = "frm_TransAssign"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmb_class_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmd_add_Click()

Dim RS_Tran As ADODB.Recordset
Dim isok As Boolean

isok = True

If txt_pin.Text <> "" And txt_td.Text <> "" And txt_tcode.Text <> "" And cmb_class.Text <> "" Then
    
    'check if td exist
    If cmb_class.Text = "Land" Then
        Set RS_Tran = New ADODB.Recordset
        RS_Tran.Open "SELECT tblland.lnd_arp" & _
            " From tblland" & _
            " WHERE (((tblland.lnd_arp)='" & txt_td.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
        
        If Not RS_Tran.EOF Then isok = False
    End If
    
    If cmb_class.Text = "Building" Then
        Set RS_Tran = New ADODB.Recordset
        RS_Tran.Open "SELECT tblbuilding.b_arp" & _
            " From tblbuilding" & _
            " WHERE (((tblbuilding.b_arp)='" & txt_td.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
        
        If Not RS_Tran.EOF Then isok = False
    End If
    
    If cmb_class.Text = "Machinery" Then
        Set RS_Tran = New ADODB.Recordset
        RS_Tran.Open "SELECT tblmachinery.m_arp" & _
            " From tblmachinery" & _
            " WHERE (((tblmachinery.m_arp)='" & txt_td.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
        
        If Not RS_Tran.EOF Then isok = False
    End If
    
    If isok = True And Is_Duplicate = False Then
        If frm_TransSub.fg_new.TextMatrix(1, 1) <> "" Then
            frm_TransSub.fg_new.AddItem ""
            frm_TransSub.fg_new.TextMatrix(frm_TransSub.fg_new.Rows - 1, 1) = cmb_class.Text
            frm_TransSub.fg_new.TextMatrix(frm_TransSub.fg_new.Rows - 1, 2) = txt_pin.Text
            frm_TransSub.fg_new.TextMatrix(frm_TransSub.fg_new.Rows - 1, 3) = txt_td.Text
            frm_TransSub.fg_new.TextMatrix(frm_TransSub.fg_new.Rows - 1, 4) = txt_tcode.Text
        Else
            frm_TransSub.fg_new.TextMatrix(1, 1) = cmb_class.Text
            frm_TransSub.fg_new.TextMatrix(1, 2) = txt_pin.Text
            frm_TransSub.fg_new.TextMatrix(1, 3) = txt_td.Text
            frm_TransSub.fg_new.TextMatrix(1, 4) = txt_tcode.Text
        End If

        Unload Me
    Else
        MsgBox "Duplicate TD!", vbCritical + vbOKOnly, "Warning!"
    End If
Else
    MsgBox "Invalid Entries!", vbCritical + vbOKOnly, "Warning!"
End If

Set RS_Tran = Nothing

End Sub

Private Function Is_Duplicate() As Boolean

Dim i As Long

Is_Duplicate = False

For i = 1 To (frm_TransSub.fg_new.Rows - 1)
    If frm_TransSub.fg_new.TextMatrix(i, 1) = txt_pin.Text And frm_TransSub.fg_new.TextMatrix(i, 2) = txt_td.Text Then
        Is_Duplicate = True
        Exit For
    End If
Next

End Function

Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub txt_PIN_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_tcode_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_td_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub
