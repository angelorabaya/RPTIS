VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Begin VB.Form frm_TransSub 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6525
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13035
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6525
   ScaleWidth      =   13035
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.CommandButton cmd_newadd 
      Caption         =   "Add"
      Enabled         =   0   'False
      Height          =   225
      Left            =   11850
      TabIndex        =   67
      Top             =   5445
      Width           =   1005
   End
   Begin VB.CommandButton cmd_ndel 
      Caption         =   "Delete"
      Enabled         =   0   'False
      Height          =   225
      Left            =   10845
      TabIndex        =   66
      Top             =   5445
      Width           =   1005
   End
   Begin VB.CommandButton cmd_oldadd 
      Caption         =   "Add"
      Enabled         =   0   'False
      Height          =   225
      Left            =   11850
      TabIndex        =   63
      Top             =   2760
      Width           =   1005
   End
   Begin VB.CommandButton cmd_odel 
      Caption         =   "Delete"
      Enabled         =   0   'False
      Height          =   225
      Left            =   10845
      TabIndex        =   62
      Top             =   2760
      Width           =   1005
   End
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   420
      Left            =   9660
      TabIndex        =   59
      Top             =   5910
      Width           =   1590
   End
   Begin VB.CommandButton cmd_update 
      Caption         =   "Update"
      Height          =   420
      Left            =   11265
      TabIndex        =   58
      Top             =   5910
      Width           =   1590
   End
   Begin VB.Frame frame_subdivision 
      Height          =   4365
      Left            =   270
      TabIndex        =   45
      Top             =   120
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CheckBox SD06 
         Caption         =   "Duly Approved Subdivision Plan"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   51
         Top             =   3615
         Width           =   3690
      End
      Begin VB.CheckBox SD05 
         Caption         =   "Certificate Authorizing Registration - CAR (from BIR)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   50
         Top             =   3285
         Width           =   4935
      End
      Begin VB.CheckBox SD04 
         Caption         =   "Tax on Transfer Payment (Province)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   49
         Top             =   2955
         Width           =   3690
      End
      Begin VB.CheckBox SD03 
         Caption         =   "Tax Clearance (Municipal Treasurer)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   48
         Top             =   2625
         Width           =   3690
      End
      Begin VB.CheckBox SD02 
         Caption         =   "COT / TD"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   47
         Top             =   1740
         Width           =   1470
      End
      Begin VB.CheckBox SD01 
         Caption         =   "Registered Deed of Conveyance"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   46
         Top             =   270
         Width           =   3375
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "2. Tax Declaration (for Non-Titled Property)"
         Height          =   195
         Left            =   660
         TabIndex        =   57
         Top             =   2370
         Width           =   3030
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "1. Certificate of Title (for Titled Property) or"
         Height          =   195
         Left            =   660
         TabIndex        =   56
         Top             =   2070
         Width           =   2970
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "4. Quit-Claim Waiver of Rights"
         Height          =   195
         Left            =   660
         TabIndex        =   55
         Top             =   1470
         Width           =   2115
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "3. Deed of Donation"
         Height          =   195
         Left            =   660
         TabIndex        =   54
         Top             =   1185
         Width           =   1440
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "2. Extra Judicial Partition"
         Height          =   195
         Left            =   660
         TabIndex        =   53
         Top             =   885
         Width           =   1725
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "1. Deed of Absolute Sale"
         Height          =   195
         Left            =   660
         TabIndex        =   52
         Top             =   600
         Width           =   1770
      End
   End
   Begin VB.Frame frame_consolidation 
      Height          =   4365
      Left            =   270
      TabIndex        =   39
      Top             =   120
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CheckBox CS01 
         Caption         =   "Affidavit of Consolidtion of Ownership / Adjudication"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   150
         TabIndex        =   43
         Top             =   285
         Width           =   4890
      End
      Begin VB.CheckBox CS02 
         Caption         =   "Tax Clearance (Municipal Treasurer)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   42
         Top             =   1065
         Width           =   4680
      End
      Begin VB.CheckBox CS03 
         Caption         =   "Sketch Plan"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   41
         Top             =   1410
         Width           =   3690
      End
      Begin VB.CheckBox CS04 
         Caption         =   "Tax Declaration of the properties to be consolidated"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   40
         Top             =   1725
         Width           =   4935
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "(Duly registered at the Register of Deeds)"
         Height          =   195
         Left            =   615
         TabIndex        =   44
         Top             =   795
         Width           =   2910
      End
   End
   Begin VB.Frame frame_discovery 
      Height          =   4365
      Left            =   270
      TabIndex        =   37
      Top             =   120
      Visible         =   0   'False
      Width           =   5145
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "No Requirements"
         Height          =   195
         Left            =   1920
         TabIndex        =   38
         Top             =   2070
         Width           =   1230
      End
   End
   Begin VB.Frame frame_reassessment 
      Height          =   4365
      Left            =   270
      TabIndex        =   33
      Top             =   120
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CheckBox RA03 
         Caption         =   "Actual Inspection Report"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   36
         Top             =   1065
         Width           =   3690
      End
      Begin VB.CheckBox RA02 
         Caption         =   "Letter Request of Land Owner"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   35
         Top             =   720
         Width           =   4680
      End
      Begin VB.CheckBox RA01 
         Caption         =   "Tax Clearance (Municipal Treasurer)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   150
         TabIndex        =   34
         Top             =   285
         Width           =   4890
      End
   End
   Begin VB.Frame frame_segregation 
      Height          =   4590
      Left            =   270
      TabIndex        =   18
      Top             =   120
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CheckBox TRS01 
         Caption         =   "Registered Deed of Conveyance"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   24
         Top             =   270
         Width           =   3375
      End
      Begin VB.CheckBox TRS02 
         Caption         =   "COT / TD"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   23
         Top             =   1740
         Width           =   1470
      End
      Begin VB.CheckBox TRS03 
         Caption         =   "Tax Clearance (Municipal Treasurer)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   22
         Top             =   2640
         Width           =   3690
      End
      Begin VB.CheckBox TRS04 
         Caption         =   "Tax on Transfer Payment (Province)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   21
         Top             =   2955
         Width           =   3690
      End
      Begin VB.CheckBox TRS05 
         Caption         =   "Certificate Authorizing Registration - CAR (from BIR)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   20
         Top             =   3285
         Width           =   4935
      End
      Begin VB.CheckBox TRS06 
         Caption         =   "Submission of"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   19
         Top             =   3615
         Width           =   3690
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "1. Deed of Absolute Sale"
         Height          =   195
         Left            =   660
         TabIndex        =   32
         Top             =   600
         Width           =   1770
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "2. Extra Judicial Partition"
         Height          =   195
         Left            =   660
         TabIndex        =   31
         Top             =   885
         Width           =   1725
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "3. Deed of Donation"
         Height          =   195
         Left            =   660
         TabIndex        =   30
         Top             =   1185
         Width           =   1440
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "4. Quit-Claim Waiver of Rights"
         Height          =   195
         Left            =   660
         TabIndex        =   29
         Top             =   1470
         Width           =   2115
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "1. Certificate of Title (for Titled Property) or"
         Height          =   195
         Left            =   660
         TabIndex        =   28
         Top             =   2070
         Width           =   2970
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         Caption         =   "2. Tax Declaration (for Non-Titled Property)"
         Height          =   195
         Left            =   660
         TabIndex        =   27
         Top             =   2370
         Width           =   3030
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         Caption         =   "1. Approved Subdivision Plan (Titled Property)"
         Height          =   195
         Left            =   675
         TabIndex        =   26
         Top             =   3930
         Width           =   3240
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         Caption         =   "2. Sketch Plan (Non-Titled Property) "
         Height          =   195
         Left            =   675
         TabIndex        =   25
         Top             =   4215
         Width           =   2595
      End
   End
   Begin VB.Frame frame_reclassification 
      Height          =   4365
      Left            =   270
      TabIndex        =   15
      Top             =   120
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CheckBox RC02 
         Caption         =   "Certification from MPDC / Zoning Coordinator as to Land Classification"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   570
         Left            =   150
         TabIndex        =   17
         Top             =   735
         Width           =   4680
      End
      Begin VB.CheckBox RC01 
         Caption         =   "Tax Clearance (Municipal Treasurer)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   150
         TabIndex        =   16
         Top             =   285
         Width           =   4890
      End
   End
   Begin VB.Frame frame_transfer 
      Height          =   4365
      Left            =   270
      TabIndex        =   2
      Top             =   120
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CheckBox TRT06 
         Caption         =   "Sketch Plan or Approved Survey Plan"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   8
         Top             =   3615
         Width           =   3690
      End
      Begin VB.CheckBox TRT05 
         Caption         =   "Certificate Authorizing Registration - CAR (from BIR)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   7
         Top             =   3285
         Width           =   4935
      End
      Begin VB.CheckBox TRT04 
         Caption         =   "Tax on Transfer Payment (Province)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   6
         Top             =   2955
         Width           =   3690
      End
      Begin VB.CheckBox TRT03 
         Caption         =   "Tax Clearance (Municipal Treasurer)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   5
         Top             =   2640
         Width           =   3690
      End
      Begin VB.CheckBox TRT02 
         Caption         =   "COT / TD"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   4
         Top             =   1740
         Width           =   1470
      End
      Begin VB.CheckBox TRT01 
         Caption         =   "Registered Deed of Conveyance"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   3
         Top             =   270
         Width           =   3375
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "2. Tax Declaration (for Non-Titled Property)"
         Height          =   195
         Left            =   660
         TabIndex        =   14
         Top             =   2370
         Width           =   3030
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "1. Certificate of Title (for Titled Property) or"
         Height          =   195
         Left            =   660
         TabIndex        =   13
         Top             =   2070
         Width           =   2970
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "4. Quit-Claim Waiver of Rights"
         Height          =   195
         Left            =   660
         TabIndex        =   12
         Top             =   1470
         Width           =   2115
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "3. Deed of Donation"
         Height          =   195
         Left            =   660
         TabIndex        =   11
         Top             =   1185
         Width           =   1440
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "2. Extra Judicial Partition"
         Height          =   195
         Left            =   660
         TabIndex        =   10
         Top             =   885
         Width           =   1725
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "1. Deed of Absolute Sale"
         Height          =   195
         Left            =   660
         TabIndex        =   9
         Top             =   600
         Width           =   1770
      End
   End
   Begin VB.TextBox tran_memo 
      Appearance      =   0  'Flat
      Height          =   1290
      Left            =   285
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   5025
      Width           =   5130
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_old 
      Height          =   2295
      Left            =   5520
      TabIndex        =   60
      Top             =   450
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   4048
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_new 
      Height          =   2115
      Left            =   5520
      TabIndex        =   64
      Top             =   3330
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   3731
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label Label25 
      BackColor       =   &H00400000&
      Caption         =   "New Pin(s) / TD"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   5520
      TabIndex        =   65
      Top             =   3105
      Width           =   7335
   End
   Begin VB.Label Label24 
      BackColor       =   &H00400000&
      Caption         =   "Affected Pin(s)"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   5520
      TabIndex        =   61
      Top             =   225
      Width           =   7335
   End
   Begin VB.Label Label8 
      BackColor       =   &H00400000&
      Caption         =   "Remarks"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   285
      TabIndex        =   1
      Top             =   4800
      Width           =   5130
   End
End
Attribute VB_Name = "frm_TransSub"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public pCtrlno As String
Public pCode As String

Private Sub cmd_cancel_Click()
    Unload Me
End Sub

Private Sub cmd_ndel_Click()

If fg_new.TextMatrix(fg_new.Row, 1) <> "" Then
    If (fg_new.Rows - 1) = 1 Then
        fg_new.TextMatrix(fg_new.Row, 1) = ""
        fg_new.TextMatrix(fg_new.Row, 2) = ""
        fg_new.TextMatrix(fg_new.Row, 3) = ""
    Else
        fg_new.RemoveItem fg_new.Row
    End If
Else
    MsgBox "Nothing to process!", vbCritical + vbOKOnly, "Warning!"
End If

End Sub

Private Sub cmd_newadd_Click()
    frm_TransAssign.Show
    frm_TransAssign.txt_tcode.Text = Left(Me.Caption, 2)
    
    If Left(Me.Caption, 2) = "PC" Or Left(Me.Caption, 2) = "DP" Or Left(Me.Caption, 2) = "DT" Or Left(Me.Caption, 2) = "RC" Then
        frm_TransAssign.txt_pin.Text = fg_old.TextMatrix(1, 2)
        frm_TransAssign.txt_pin.Locked = True
    End If
    If Left(Me.Caption, 3) = "TRT" Then
        frm_TransAssign.txt_pin.Text = fg_old.TextMatrix(1, 2)
        frm_TransAssign.txt_pin.Locked = True
    End If
    If Left(Me.Caption, 2) = "DC" Then
        frm_TransAssign.cmb_class.Enabled = True
        frm_TransAssign.cmb_class.SetFocus
    End If
    
    If fg_old.TextMatrix(1, 1) <> "" Then frm_TransAssign.cmb_class.Text = fg_old.TextMatrix(1, 1)
    
End Sub

Private Sub cmd_odel_Click()

If fg_old.TextMatrix(fg_old.Row, 1) <> "" Then
    If (fg_old.Rows - 1) = 1 Then
        fg_old.TextMatrix(fg_old.Row, 1) = ""
        fg_old.TextMatrix(fg_old.Row, 2) = ""
        fg_old.TextMatrix(fg_old.Row, 3) = ""
        fg_old.TextMatrix(fg_old.Row, 4) = ""
    Else
        fg_old.RemoveItem fg_old.Row
    End If
Else
    MsgBox "Nothing to process!", vbCritical + vbOKOnly, "Warning!"
End If

End Sub

Private Sub cmd_oldadd_Click()
    frm_TransAddPIN.Show
End Sub

Private Sub cmd_update_Click()

Dim RS_Pending As ADODB.Recordset
Dim RS_Old As ADODB.Recordset
Dim RS_New As ADODB.Recordset
Dim RS_Tran As ADODB.Recordset
Dim RS_Refa As ADODB.Recordset
Dim RS_Refb As ADODB.Recordset
Dim RS_Refc As ADODB.Recordset
Dim RS_Refd As ADODB.Recordset
Dim i, ii As Long
Dim lCancel, ltd, lPin As String

Set RS_Pending = New ADODB.Recordset
RS_Pending.Open "SELECT *" & _
    " From tbltransactions" & _
    " WHERE (((tbltransactions.tran_ctrlno)=" & pCtrlno & "))", oCon_Svr, adOpenStatic, adLockOptimistic

If Not RS_Pending.EOF Then
    Select Case Left(frm_TransSub.Caption, 2)
        Case "RC"
            RS_Pending("tran_1") = RC01.Value
            RS_Pending("tran_2") = RC02.Value
        Case "TR"
            If Left(frm_TransSub.Caption, 3) = "TRS" Then
                RS_Pending("tran_1") = TRS01.Value
                RS_Pending("tran_2") = TRS02.Value
                RS_Pending("tran_3") = TRS03.Value
                RS_Pending("tran_4") = TRS04.Value
                RS_Pending("tran_5") = TRS05.Value
                RS_Pending("tran_6") = TRS06.Value
            Else
                RS_Pending("tran_1") = TRT01.Value
                RS_Pending("tran_2") = TRT02.Value
                RS_Pending("tran_3") = TRT03.Value
                RS_Pending("tran_4") = TRT04.Value
                RS_Pending("tran_5") = TRT05.Value
                RS_Pending("tran_6") = TRT06.Value
            End If
        Case "SD"
            RS_Pending("tran_1") = SD01.Value
            RS_Pending("tran_2") = SD02.Value
            RS_Pending("tran_3") = SD03.Value
            RS_Pending("tran_4") = SD04.Value
            RS_Pending("tran_5") = SD05.Value
            RS_Pending("tran_6") = SD06.Value
        Case "PC"
            RS_Pending("tran_1") = RA01.Value
            RS_Pending("tran_2") = RA02.Value
            RS_Pending("tran_3") = RA03.Value
        Case "DP"
            RS_Pending("tran_1") = RA01.Value
            RS_Pending("tran_2") = RA02.Value
            RS_Pending("tran_3") = RA03.Value
        Case "DT"
            RS_Pending("tran_1") = RA01.Value
            RS_Pending("tran_2") = RA02.Value
            RS_Pending("tran_3") = RA03.Value
        Case "CS"
            RS_Pending("tran_1") = CS01.Value
            RS_Pending("tran_2") = CS02.Value
            RS_Pending("tran_3") = CS03.Value
            RS_Pending("tran_4") = CS04.Value
    End Select
End If

If tran_memo.Text <> "" Then
    RS_Pending("tran_notes") = tran_memo.Text
End If

RS_Pending.Update

Set RS_Pending = Nothing

'update tbltransactions
If fg_new.TextMatrix(1, 1) <> "" Or Right(Me.Caption, 5) = "(PCD)" Then
        
    'add to tran details (old)
    Set RS_Old = New ADODB.Recordset
    RS_Old.Open "SELECT * FROM tbltranold" & _
        " WHERE (((tbltranold.to_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    For i = 1 To (fg_old.Rows - 1)
        RS_Old.AddNew
        RS_Old("to_lnkctrlno") = pCtrlno
        RS_Old("to_category") = fg_old.TextMatrix(i, 1)
        RS_Old("to_pin") = fg_old.TextMatrix(i, 2)
        RS_Old("to_td") = UCase(fg_old.TextMatrix(i, 3))
        RS_Old.Update
    Next
    
    Set RS_Old = Nothing
    
    If fg_new.TextMatrix(1, 1) <> "" Then
        'add to tran details (new)
        Set RS_New = New ADODB.Recordset
        RS_New.Open "SELECT * FROM tbltrannew WHERE (((tbltrannew.tn_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
        For i = 1 To (fg_new.Rows - 1)
            RS_New.AddNew
            RS_New("tn_lnkctrlno") = pCtrlno
            RS_New("tn_category") = fg_new.TextMatrix(i, 1)
            RS_New("tn_pin") = fg_new.TextMatrix(i, 2)
            RS_New("tn_td") = UCase(fg_new.TextMatrix(i, 3))
            RS_New.Update
        Next
    End If
    
    Set RS_New = Nothing
    
    If Right(Me.Caption, 5) = "(PCD)" Then
        lCancel = "D"
    Else
        lCancel = "C"
    End If
    
    'check if land/building/machinery
    For i = 1 To (fg_old.Rows - 1)
        If fg_old.TextMatrix(i, 1) = "Land" Then
            Set RS_Old = New ADODB.Recordset
            RS_Old.Open "UPDATE tblland SET tblland.lnd_status = '" & lCancel & "'" & _
                " WHERE (((tblland.lnd_pin)='" & fg_old.TextMatrix(i, 2) & "') AND ((tblland.lnd_arp)='" & fg_old.TextMatrix(i, 3) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
        End If
        
        If fg_old.TextMatrix(i, 1) = "Building" Then
            Set RS_Old = New ADODB.Recordset
            RS_Old.Open "UPDATE tblbuilding SET tblbuilding.b_status = '" & lCancel & "'" & _
                " WHERE (((tblbuilding.b_pin)='" & fg_old.TextMatrix(i, 2) & "') AND ((tblbuilding.b_arp)='" & fg_old.TextMatrix(i, 3) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
        End If
        
        If fg_old.TextMatrix(i, 1) = "Machinery" Then
            Set RS_Old = New ADODB.Recordset
            RS_Old.Open "UPDATE tblmachinery SET tblmachinery.m_status = '" & lCancel & "'" & _
                " WHERE (((tblmachinery.m_pin)='" & fg_old.TextMatrix(i, 2) & "') AND ((tblmachinery.m_arp)='" & fg_old.TextMatrix(i, 3) & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
        End If
        
        Set RS_Old = Nothing
    Next
    
    'add new entries
    
    For i = 1 To (fg_new.Rows - 1)
        If fg_new.TextMatrix(i, 1) = "Land" Then
            Set RS_New = New ADODB.Recordset
            RS_New.Open "SELECT * FROM tblland WHERE (((tblland.lnd_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
        
            RS_New.AddNew
            RS_New("lnd_pin") = fg_new.TextMatrix(i, 2)
            
            'If pMask = "052.12" Then
            '    RS_New("lnd_opin") = Left(fg_new.TextMatrix(i, 1), 7) & Mid(fg_new.TextMatrix(i, 1), 9, 4) & Mid(fg_new.TextMatrix(i, 1), 14, 3) & "0" & Right(fg_new.TextMatrix(i, 1), 2)
            'End If
            
            'check old tds
            If fg_old.Rows - 1 = 1 Then
                ltd = fg_old.TextMatrix(1, 3)
                lPin = fg_old.TextMatrix(1, 2)
            Else
                For ii = 1 To fg_old.Rows - 1
                    ltd = ltd & "," & fg_old.TextMatrix(ii, 3)
                    lPin = lPin & "," & fg_old.TextMatrix(ii, 2)
                Next
                ltd = Mid(ltd, 2, Len(ltd) - 1)
                lPin = Mid(lPin, 2, Len(lPin) - 1)
            End If
            
            RS_New("lnd_tcode") = pCode
            RS_New("lnd_arp") = UCase(fg_new.TextMatrix(i, 3))
            RS_New("lnd_spin") = lPin 'fg_old.TextMatrix(1, 2)
            RS_New("lnd_std") = ltd 'fg_old.TextMatrix(1, 3)
            RS_New("lnd_spowner") = fg_old.TextMatrix(1, 4)
            RS_New("lnd_tax") = 1
            
            If pCode = "TRT" Then
                Set RS_Refa = New ADODB.Recordset
                RS_Refa.Open "SELECT tblland.lnd_pin, tblland.lnd_arp, tblland.lnd_oct, tblland.lnd_date, tblland.lnd_survey, tblland.lnd_lot, tblland.lnd_blk, tblland.lnd_plstreet, tblland.lnd_north, tblland.lnd_east, tblland.lnd_south, tblland.lnd_west, tblland.lnd_tax, tblland.lnd_qtr, tblland.lnd_yr, tbllandladtl.la_area, tbllandladtl.la_avalue" & _
                    " FROM tblland INNER JOIN tbllandladtl ON tblland.lnd_ctrlno = tbllandladtl.la_lnkctrlno" & _
                    " WHERE (((tblland.lnd_pin)='" & fg_old.TextMatrix(1, 2) & "') AND ((tblland.lnd_arp)='" & fg_old.TextMatrix(1, 3) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
                
                If Not RS_Refa.EOF Then
                    RS_New("lnd_oct") = RS_Refa("lnd_oct")
                    RS_New("lnd_date") = RS_Refa("lnd_date")
                    RS_New("lnd_survey") = RS_Refa("lnd_survey")
                    RS_New("lnd_lot") = RS_Refa("lnd_lot")
                    RS_New("lnd_blk") = RS_Refa("lnd_blk")
                    RS_New("lnd_plstreet") = RS_Refa("lnd_plstreet")
                    RS_New("lnd_north") = RS_Refa("lnd_north")
                    RS_New("lnd_east") = RS_Refa("lnd_east")
                    RS_New("lnd_south") = RS_Refa("lnd_south")
                    RS_New("lnd_west") = RS_Refa("lnd_west")
                    RS_New("lnd_tax") = RS_Refa("lnd_tax")
                    RS_New("lnd_sqtr") = RS_Refa("lnd_qtr")
                    RS_New("lnd_syear") = RS_Refa("lnd_yr")
                    
                    'RS_New("lnd_sparea") = RS_Refa("la_area")
                    'RS_New("lnd_spav") = RS_Refa("la_avalue")
                End If
                
                Set RS_Refa = Nothing
            End If
            
            RS_New.Update
            
            Set RS_New = Nothing
            
            If pCode = "TRT" Then
                'get ctrlno
                Set RS_Refa = New ADODB.Recordset
                RS_Refa.Open "SELECT tblland.lnd_ctrlno, tblland.lnd_pin, tblland.lnd_arp" & _
                    " From tblland" & _
                    " WHERE (((tblland.lnd_pin)='" & fg_new.TextMatrix(i, 1) & "') AND ((tblland.lnd_arp)='" & fg_new.TextMatrix(i, 2) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
                
                If Not RS_Refa.EOF Then
                    'get old affected pin
                    Set RS_Refb = New ADODB.Recordset
                    RS_Refb.Open "SELECT tblland.lnd_ctrlno, tblland.lnd_pin, tblland.lnd_arp" & _
                        " From tblland" & _
                        " WHERE (((tblland.lnd_pin)='" & fg_old.TextMatrix(1, 2) & "') AND ((tblland.lnd_arp)='" & fg_old.TextMatrix(1, 3) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
                    
                    If Not RS_Refb.EOF Then
                        'get details
                        Set RS_Refc = New ADODB.Recordset
                        RS_Refc.Open "SELECT * FROM tbllandladtl" & _
                            " WHERE (((tbllandladtl.la_lnkctrlno)=" & RS_Refb("lnd_ctrlno") & "))", oCon_Svr, adOpenStatic, adLockReadOnly
                        
                        Do While Not RS_Refc.EOF
                            Set RS_Refd = New ADODB.Recordset
                            RS_Refd.Open "SELECT * FROM tbllandladtl" & _
                                " WHERE (((tbllandladtl.la_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
                            
                            RS_Refd.AddNew
                            RS_Refd("la_lnkctrlno") = RS_Refa("lnd_ctrlno")
                            RS_Refd("la_class") = RS_Refc("la_class")
                            RS_Refd("la_sclass") = RS_Refc("la_sclass")
                            RS_Refd("la_area") = RS_Refc("la_area")
                            RS_Refd("la_uvalue") = RS_Refc("la_uvalue")
                            RS_Refd("la_bmarketvalue") = RS_Refc("la_bmarketvalue")
                            RS_Refd("la_afactors") = RS_Refc("la_afactors")
                            RS_Refd("la_padj") = RS_Refc("la_padj")
                            RS_Refd("la_vadj") = RS_Refc("la_vadj")
                            RS_Refd("la_mvalue") = RS_Refc("la_mvalue")
                            RS_Refd("la_actualuse") = RS_Refc("la_actualuse")
                            RS_Refd("la_alevel") = RS_Refc("la_alevel")
                            RS_Refd("la_avalue") = RS_Refc("la_avalue")
                            RS_Refd("la_corner") = RS_Refc("la_corner")
                            RS_Refd.Update
                            
                            Set RS_Refd = Nothing
                            
                            RS_Refc.MoveNext
                        Loop
                        
                        Set RS_Refc = Nothing
                        
                        Set RS_Refc = New ADODB.Recordset
                        RS_Refc.Open "SELECT * FROM tbllandoidtl" & _
                            " WHERE (((tbllandoidtl.oi_lnkctrlno)=" & RS_Refb("lnd_ctrlno") & "))", oCon_Svr, adOpenStatic, adLockReadOnly
                        
                        Do While Not RS_Refc.EOF
                            Set RS_Refd = New ADODB.Recordset
                            RS_Refd.Open "SELECT * FROM tbllandoidtl" & _
                                " WHERE (((tbllandoidtl.oi_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
                            
                            RS_Refd.AddNew
                            RS_Refd("oi_lnkctrlno") = RS_Refa("lnd_ctrlno")
                            RS_Refd("oi_kind") = RS_Refc("oi_kind")
                            RS_Refd("oi_total") = RS_Refc("oi_total")
                            RS_Refd("oi_uvalue") = RS_Refc("oi_uvalue")
                            RS_Refd("oi_bmarketvalue") = RS_Refc("oi_bmarketvalue")
                            RS_Refd("oi_afactors") = RS_Refc("oi_afactors")
                            RS_Refd("oi_padj") = RS_Refc("oi_padj")
                            RS_Refd("oi_vadj") = RS_Refc("oi_vadj")
                            RS_Refd("oi_mvalue") = RS_Refc("oi_mvalue")
                            RS_Refd("oi_alevel") = RS_Refc("oi_alevel")
                            RS_Refd("oi_avalue") = RS_Refc("oi_avalue")
                            RS_Refd.Update
                            
                            Set RS_Refd = Nothing
                        
                            RS_Refc.MoveNext
                        Loop
                        
                        Set RS_Refc = Nothing
                    End If
                    
                    Set RS_Refb = Nothing
                End If
                
                Set RS_Refa = Nothing
            End If
                        
        End If
        
        If fg_new.TextMatrix(i, 1) = "Building" Then
            Set RS_New = New ADODB.Recordset
            RS_New.Open "SELECT * FROM tblbuilding WHERE (((tblbuilding.b_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
        
            RS_New.AddNew
            RS_New("b_pin") = fg_new.TextMatrix(i, 2)
            RS_New("b_arp") = UCase(fg_new.TextMatrix(i, 3))
            RS_New("b_tcode") = pCode
            RS_New("b_spin") = fg_old.TextMatrix(1, 2)
            RS_New("b_std") = fg_old.TextMatrix(1, 3)
            RS_New("b_spowner") = fg_old.TextMatrix(1, 4)
            RS_New("b_tax") = 1
            RS_New.Update
            
            Set RS_New = Nothing
        End If
        
        If fg_new.TextMatrix(i, 1) = "Machinery" Then
            Set RS_New = New ADODB.Recordset
            RS_New.Open "SELECT * FROM tblmachinery WHERE (((tblmachinery.m_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
        
            RS_New.AddNew
            RS_New("m_pin") = fg_new.TextMatrix(i, 2)
            RS_New("m_arp") = UCase(fg_new.TextMatrix(i, 3))
            RS_New("m_tcode") = pCode
            RS_New("m_spin") = fg_old.TextMatrix(1, 2)
            RS_New("m_std") = fg_old.TextMatrix(1, 3)
            RS_New("m_spowner") = fg_old.TextMatrix(1, 4)
            RS_New("m_tax") = 1
            RS_New.Update
            
            Set RS_New = Nothing
        End If
    Next
        
    'update transaction to Done
    Set RS_Tran = New ADODB.Recordset
    RS_Tran.Open "UPDATE tbltransactions SET tbltransactions.tran_status = 'D'" & _
        " WHERE (((tbltransactions.tran_ctrlno)=" & pCtrlno & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    Call frm_Transactions.Populate_Pending
    Call frm_Transactions.Populate_Done

End If

Set RS_Pending = Nothing
Set RS_Old = Nothing
Set RS_New = Nothing
Set RS_Tran = Nothing

Unload Me

End Sub

Private Sub CS01_Click()
    Call Check_Frame2
End Sub

Private Sub Check_Frame2()

If CS01.Value = 1 And CS02.Value = 1 And CS03.Value = 1 And CS04.Value = 1 Then
    cmd_oldadd.Enabled = True
    cmd_odel.Enabled = True
    cmd_newadd.Enabled = True
    cmd_ndel.Enabled = True
Else
    cmd_oldadd.Enabled = False
    cmd_odel.Enabled = False
    cmd_newadd.Enabled = False
    cmd_ndel.Enabled = False
End If

End Sub

Private Sub CS02_Click()
    Call Check_Frame2
End Sub

Private Sub CS03_Click()
    Call Check_Frame2
End Sub

Private Sub CS04_Click()
    Call Check_Frame2
End Sub

Private Sub Form_Load()

Call Get_Init

End Sub

Public Sub Get_Init()

Dim RS_Pending As ADODB.Recordset

Set RS_Pending = New ADODB.Recordset
RS_Pending.Open "SELECT *" & _
    " From tbltransactions" & _
    " WHERE (((tbltransactions.tran_ctrlno)=" & frm_Transactions.fg_Pending.TextMatrix(frm_Transactions.fg_Pending.Row, 6) & "))", oCon_Svr, adOpenStatic, adLockOptimistic

If Not RS_Pending.EOF Then
    
    Select Case Left(frm_Transactions.fg_Pending.TextMatrix(frm_Transactions.fg_Pending.Row, 4), 2)
        Case "RC"
            RC01.Value = RS_Pending("tran_1")
            RC02.Value = RS_Pending("tran_2")
        Case "TR"
            If frm_Transactions.fg_Pending.TextMatrix(frm_Transactions.fg_Pending.Row, 4) = "TRS" Then
                TRS01.Value = RS_Pending("tran_1")
                TRS02.Value = RS_Pending("tran_2")
                TRS03.Value = RS_Pending("tran_3")
                TRS04.Value = RS_Pending("tran_4")
                TRS05.Value = RS_Pending("tran_5")
                TRS06.Value = RS_Pending("tran_6")
            Else
                TRT01.Value = RS_Pending("tran_1")
                TRT02.Value = RS_Pending("tran_2")
                TRT03.Value = RS_Pending("tran_3")
                TRT04.Value = RS_Pending("tran_4")
                TRT05.Value = RS_Pending("tran_5")
                TRT06.Value = RS_Pending("tran_6")
            End If
        Case "SD"
            SD01.Value = RS_Pending("tran_1")
            SD02.Value = RS_Pending("tran_2")
            SD03.Value = RS_Pending("tran_3")
            SD04.Value = RS_Pending("tran_4")
            SD05.Value = RS_Pending("tran_5")
            SD06.Value = RS_Pending("tran_6")
        Case "PC"
            RA01.Value = RS_Pending("tran_1")
            RA02.Value = RS_Pending("tran_2")
            RA03.Value = RS_Pending("tran_3")
        Case "DP"
            RA01.Value = RS_Pending("tran_1")
            RA02.Value = RS_Pending("tran_2")
            RA03.Value = RS_Pending("tran_3")
        Case "DT"
            RA01.Value = RS_Pending("tran_1")
            RA02.Value = RS_Pending("tran_2")
            RA03.Value = RS_Pending("tran_3")
        Case "CS"
            CS01.Value = RS_Pending("tran_1")
            CS02.Value = RS_Pending("tran_2")
            CS03.Value = RS_Pending("tran_3")
            CS04.Value = RS_Pending("tran_4")
    End Select
End If

If Not IsNull(RS_Pending("tran_notes")) Then
    tran_memo.Text = RS_Pending("tran_notes")
End If

Set RS_Pending = Nothing

'populate old grid
fg_old.Cols = 5
fg_old.Rows = 2

fg_old.ColWidth(0) = 200
fg_old.ColWidth(1) = 1500
fg_old.ColWidth(2) = 2000
fg_old.ColWidth(3) = 1700
fg_old.ColWidth(4) = 2500

fg_old.TextMatrix(0, 1) = "Classification"
fg_old.TextMatrix(0, 2) = "PIN"
fg_old.TextMatrix(0, 3) = "TD"
fg_old.TextMatrix(0, 4) = "Owner"

'populate new grid
fg_new.Cols = 5
fg_new.Rows = 2

fg_new.ColWidth(0) = 200
fg_new.ColWidth(1) = 1500
fg_new.ColWidth(2) = 2000
fg_new.ColWidth(3) = 1700
fg_new.ColWidth(4) = 1000

fg_new.TextMatrix(0, 1) = "Classification"
fg_new.TextMatrix(0, 2) = "PIN"
fg_new.TextMatrix(0, 3) = "TD"
fg_new.TextMatrix(0, 4) = "Code"

End Sub

Private Sub RA01_Click()
    Call Check_Frame3
End Sub

Private Sub Check_Frame3()

If RA01.Value = 1 And RA02.Value = 1 And RA03.Value = 1 Then
    cmd_oldadd.Enabled = True
    cmd_odel.Enabled = True
    cmd_newadd.Enabled = True
    cmd_ndel.Enabled = True
Else
    cmd_oldadd.Enabled = False
    cmd_odel.Enabled = False
    cmd_newadd.Enabled = False
    cmd_ndel.Enabled = False
End If

End Sub

Private Sub RA02_Click()
    Call Check_Frame3
End Sub

Private Sub RA03_Click()
    Call Check_Frame3
End Sub

Private Sub RC01_Click()
    Call Check_Frame5
End Sub

Private Sub Check_Frame5()

If RC01.Value = 1 And RC02.Value = 1 Then
    cmd_oldadd.Enabled = True
    cmd_odel.Enabled = True
    cmd_newadd.Enabled = True
    cmd_ndel.Enabled = True
Else
    cmd_oldadd.Enabled = False
    cmd_odel.Enabled = False
    cmd_newadd.Enabled = False
    cmd_ndel.Enabled = False
End If

End Sub

Private Sub RC02_Click()
    Call Check_Frame5
End Sub

Private Sub SD01_Click()
    Call Check_Frame1
End Sub

Private Sub Check_Frame1()

If SD01.Value = 1 And SD02.Value = 1 And SD03.Value = 1 And SD04.Value = 1 And SD05.Value = 1 And SD06.Value = 1 Then
    cmd_oldadd.Enabled = True
    cmd_odel.Enabled = True
    cmd_newadd.Enabled = True
    cmd_ndel.Enabled = True
Else
    cmd_oldadd.Enabled = False
    cmd_odel.Enabled = False
    cmd_newadd.Enabled = False
    cmd_ndel.Enabled = False
End If

End Sub

Private Sub SD02_Click()
    Call Check_Frame1
End Sub

Private Sub SD03_Click()
    Call Check_Frame1
End Sub

Private Sub SD04_Click()
    Call Check_Frame1
End Sub

Private Sub SD05_Click()
    Call Check_Frame1
End Sub

Private Sub SD06_Click()
    Call Check_Frame1
End Sub

Private Sub TRS01_Click()
    Call Check_Frame4
End Sub

Private Sub Check_Frame4()

If TRS01.Value = 1 And TRS02.Value = 1 And TRS03.Value = 1 And TRS04.Value = 1 And TRS05.Value = 1 And TRS06.Value = 1 Then
    cmd_oldadd.Enabled = True
    cmd_odel.Enabled = True
    cmd_newadd.Enabled = True
    cmd_ndel.Enabled = True
Else
    cmd_oldadd.Enabled = False
    cmd_odel.Enabled = False
    cmd_newadd.Enabled = False
    cmd_ndel.Enabled = False
End If

End Sub

Private Sub TRS02_Click()
    Call Check_Frame4
End Sub

Private Sub TRS03_Click()
    Call Check_Frame4
End Sub

Private Sub TRS04_Click()
    Call Check_Frame4
End Sub

Private Sub TRS05_Click()
    Call Check_Frame4
End Sub

Private Sub TRS06_Click()
    Call Check_Frame4
End Sub

Private Sub TRT01_Click()
    Call Check_Frame6
End Sub

Private Sub Check_Frame6()

If TRT01.Value = 1 And TRT02.Value = 1 And TRT03.Value = 1 And TRT04.Value = 1 And TRT05.Value = 1 And TRT06.Value = 1 Then
    cmd_oldadd.Enabled = True
    cmd_odel.Enabled = True
    cmd_newadd.Enabled = True
    cmd_ndel.Enabled = True
Else
    cmd_oldadd.Enabled = False
    cmd_odel.Enabled = False
    cmd_newadd.Enabled = False
    cmd_ndel.Enabled = False
End If

End Sub

Private Sub TRT02_Click()
    Call Check_Frame6
End Sub

Private Sub TRT03_Click()
    Call Check_Frame6
End Sub

Private Sub TRT04_Click()
    Call Check_Frame6
End Sub

Private Sub TRT05_Click()
    Call Check_Frame6
End Sub

Private Sub TRT06_Click()
    Call Check_Frame6
End Sub
