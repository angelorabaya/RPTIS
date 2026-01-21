VERSION 5.00
Begin VB.Form frm_printers 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Available Printer(s)"
   ClientHeight    =   2640
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2640
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "&Cancel"
      Height          =   300
      Left            =   2595
      TabIndex        =   2
      Top             =   2160
      Width           =   945
   End
   Begin VB.CommandButton cmd_select 
      Caption         =   "&Select"
      Default         =   -1  'True
      Height          =   300
      Left            =   3540
      TabIndex        =   1
      Top             =   2160
      Width           =   945
   End
   Begin VB.ListBox lst_printers 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1980
      Left            =   225
      TabIndex        =   0
      Top             =   120
      Width           =   4260
   End
   Begin VB.Label lbl_cprinter 
      Height          =   285
      Left            =   240
      TabIndex        =   3
      Top             =   2160
      Width           =   2250
   End
End
Attribute VB_Name = "frm_printers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public pApp As String
Public pPrint As String
Dim prn As VB.Printer

Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub cmd_select_Click()
    'For Each prn In VB.Printers
        'If prn.DeviceName = lst_printers.Text Then
            'Set VB.Printer = prn
            'Set Printer = prn
            
            Dim w As New WshNetwork

            w.SetDefaultPrinter (lst_printers.Text)
            Set w = Nothing
            
            Unload Me
            
            If pApp = "L" Then
                If pPrint = "TD" Then
                    Call frm_LAND.Taxdec_Print("TC")
                Else
                    Call frm_LAND.Taxdec_Print("N")
                End If
            End If
            If pApp = "B" Then
                If pPrint = "TD" Then
                    Call frm_BUILDING.Taxdec_Print("TC")
                Else
                    Call frm_BUILDING.Taxdec_Print("N")
                End If
            End If
            If pApp = "M" Then
                If pPrint = "TD" Then
                    Call frm_MACHINERY.Taxdec_Print("TC")
                Else
                    Call frm_MACHINERY.Taxdec_Print("N")
                End If
            End If
            
        'End If
    'Next
End Sub

Private Sub Form_Load()
    lbl_cprinter.Caption = Printer.DeviceName
    Call Get_Printers
End Sub

Private Sub Get_Printers()

For Each prn In VB.Printers
    lst_printers.AddItem prn.DeviceName
Next

lst_printers.Text = Printer.DeviceName

End Sub
