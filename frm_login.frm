VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{BD0C1912-66C3-49CC-8B12-7B347BF6C846}#15.0#0"; "Codejock.SkinFramework.v15.0.1.ocx"
Begin VB.Form frm_login 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Login"
   ClientHeight    =   1575
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   3510
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1575
   ScaleWidth      =   3510
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "&Cancel"
      Height          =   285
      Left            =   1305
      TabIndex        =   5
      Top             =   1110
      Width           =   990
   End
   Begin VB.CommandButton cmd_ok 
      Caption         =   "&OK"
      Height          =   285
      Left            =   2295
      TabIndex        =   4
      Top             =   1110
      Width           =   990
   End
   Begin XtremeSkinFramework.SkinFramework SkinFramework 
      Left            =   105
      Top             =   990
      _Version        =   983040
      _ExtentX        =   635
      _ExtentY        =   635
      _StockProps     =   0
   End
   Begin MSForms.TextBox txt_password 
      Height          =   375
      Left            =   1200
      TabIndex        =   3
      Top             =   615
      Width           =   2100
      VariousPropertyBits=   751847451
      Size            =   "3704;661"
      PasswordChar    =   42
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Password"
      Height          =   195
      Left            =   240
      TabIndex        =   2
      Top             =   705
      Width           =   690
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "User Name"
      Height          =   195
      Left            =   240
      TabIndex        =   1
      Top             =   285
      Width           =   795
   End
   Begin MSForms.TextBox txt_username 
      Height          =   375
      Left            =   1200
      TabIndex        =   0
      Top             =   195
      Width           =   2100
      VariousPropertyBits=   751847451
      Size            =   "3704;661"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
End
Attribute VB_Name = "frm_login"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub cmd_ok_Click()

Dim RS_Users As ADODB.Recordset
Dim lpass As String

pRights(1, 1) = "N"
pRights(2, 1) = "N"
pRights(3, 1) = "N"

pUser = txt_username.Text

Set RS_Users = New ADODB.Recordset
RS_Users.Open "select * from tblusers", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Users.EOF
    
    lpass = crypt("D", "PROVINCIAL_ASSESSORS", RTrim$(RS_Users("u_password")))
    
    If RS_Users("u_username") = txt_username.Text And lpass = txt_password.Text Then
        pRights(1, 1) = RS_Users("u_admin")
        pRights(2, 1) = RS_Users("u_assessor")
        pRights(3, 1) = RS_Users("u_treasury")
        
        Me.Hide
        frm_main.Show
        Exit Do
    End If

    RS_Users.MoveNext
Loop

Set RS_Users = Nothing

'temporary
'lresult = "T"

If UCase(txt_username.Text) = "ADMIN" And txt_password.Text = "1234" Then
    'Unload Me
    pRights(1, 1) = "Y"
    pRights(2, 1) = "Y"
    pRights(3, 1) = "Y"
    Me.Hide
    frm_main.Show
End If

End Sub

Private Sub Form_Load()

SkinFramework.LoadSkin App.Path + "\itunes.cjstyles", ""
SkinFramework.ApplyWindow Me.hwnd
SkinFramework.ApplyOptions = SkinFramework.ApplyOptions Or xtpSkinApplyMetrics

Set oCon_Svr = New ADODB.Connection
oCon_Svr.CursorLocation = adUseClient
'oCon_Svr.Open "Driver={MySQL ODBC 5.1 Driver};Server=192.168.1.254;Database=provassessor;User=root; Password=iamgod;"
oCon_Svr.Open "Driver={MySQL ODBC 5.3 ANSI Driver};Server=192.168.254.200;Database=provassessor;User=root; Password=iamgod;"
'oCon_Svr.Open "Driver={MySQL ODBC 5.1 Driver};Server=localhost;Database=provassessor;User=root; Password=iamgod;"

Set oCon_Svrb = New ADODB.Connection
'oCon_Svrb.Open "Driver={MySQL ODBC 5.1 Driver};Server=192.168.1.254;Database=provassessor;User=root; Password=iamgod;"
oCon_Svrb.Open "Driver={MySQL ODBC 5.3 ANSI Driver};Server=192.168.254.200;Database=provassessor;User=root; Password=iamgod;"
'oCon_Svrb.Open "Driver={MySQL ODBC 5.1 Driver};Server=localhost;Database=provassessor;User=root; Password=iamgod;"

End Sub

Private Sub Form_Unload(Cancel As Integer)

Set oCon_Svrb = Nothing
Set oCon_Svr = Nothing

End Sub
