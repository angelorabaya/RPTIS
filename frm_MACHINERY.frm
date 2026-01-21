VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frm_MACHINERY 
   Caption         =   "Machinery Module"
   ClientHeight    =   9480
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14145
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9480
   ScaleWidth      =   14145
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_lkp 
      Caption         =   "@"
      Height          =   705
      Left            =   3570
      TabIndex        =   89
      TabStop         =   0   'False
      Top             =   540
      Width           =   390
   End
   Begin VB.ComboBox cmb_status 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frm_MACHINERY.frx":0000
      Left            =   1035
      List            =   "frm_MACHINERY.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   180
      Width           =   2925
   End
   Begin VB.CommandButton cmd_dPAppraisaldel 
      Caption         =   "Delete"
      Height          =   225
      Left            =   12660
      Style           =   1  'Graphical
      TabIndex        =   86
      Top             =   2520
      Width           =   645
   End
   Begin VB.CommandButton cmd_save 
      Appearance      =   0  'Flat
      Caption         =   "&Save"
      Enabled         =   0   'False
      Height          =   360
      Left            =   12555
      TabIndex        =   37
      Top             =   8925
      Width           =   1380
   End
   Begin VB.CommandButton cmd_update 
      Appearance      =   0  'Flat
      Caption         =   "&Update"
      Enabled         =   0   'False
      Height          =   360
      Left            =   11175
      TabIndex        =   38
      Top             =   8925
      Width           =   1380
   End
   Begin VB.CommandButton cmd_PAppraisal 
      Caption         =   "Add"
      Height          =   225
      Left            =   13305
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   2520
      Width           =   645
   End
   Begin VB.ComboBox dc_ab 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9645
      TabIndex        =   23
      Top             =   6900
      Width           =   2685
   End
   Begin VB.ComboBox dc_ra 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9645
      TabIndex        =   21
      Top             =   6510
      Width           =   2685
   End
   Begin VB.ComboBox dc_aa 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9645
      TabIndex        =   19
      Top             =   6135
      Width           =   2685
   End
   Begin MSMask.MaskEdBox txt_pin 
      Height          =   330
      Left            =   1035
      TabIndex        =   1
      Top             =   540
      Width           =   2520
      _ExtentX        =   4445
      _ExtentY        =   582
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16777215
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   "_"
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_PAppraisal 
      Height          =   1830
      Left            =   240
      TabIndex        =   57
      Top             =   2745
      Width           =   13710
      _ExtentX        =   24183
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_PAssessment 
      Height          =   915
      Left            =   240
      TabIndex        =   59
      Top             =   4890
      Width           =   13695
      _ExtentX        =   24156
      _ExtentY        =   1614
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSMask.MaskEdBox txt_aadate 
      Height          =   330
      Left            =   12810
      TabIndex        =   20
      Top             =   6105
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   582
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txt_radate 
      Height          =   330
      Left            =   12810
      TabIndex        =   22
      Top             =   6495
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   582
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txt_abdate 
      Height          =   330
      Left            =   12810
      TabIndex        =   24
      Top             =   6885
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   582
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txt_eradate 
      Height          =   330
      Left            =   3345
      TabIndex        =   26
      Top             =   7320
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   582
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txt_rpdate 
      Height          =   300
      Left            =   5190
      TabIndex        =   36
      Top             =   8925
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton cmd_taxdec 
      Caption         =   "Print TD"
      Enabled         =   0   'False
      Height          =   360
      Left            =   6885
      TabIndex        =   40
      Top             =   8925
      Width           =   1380
   End
   Begin VB.CommandButton cmd_taxdectc 
      Caption         =   "Print TD (TC)"
      Enabled         =   0   'False
      Height          =   360
      Left            =   8250
      TabIndex        =   41
      Top             =   8925
      Width           =   1575
   End
   Begin VB.CommandButton cmd_delete 
      Appearance      =   0  'Flat
      Caption         =   "&Delete"
      Enabled         =   0   'False
      Height          =   360
      Left            =   9810
      TabIndex        =   39
      Top             =   8925
      Width           =   1380
   End
   Begin MSMask.MaskEdBox txt_opin 
      Height          =   330
      Left            =   1035
      TabIndex        =   2
      Top             =   915
      Width           =   2520
      _ExtentX        =   4445
      _ExtentY        =   582
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16777215
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   "_"
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "OPIN"
      Height          =   195
      Left            =   255
      TabIndex        =   90
      Top             =   975
      Width           =   390
   End
   Begin MSForms.TextBox cmb_owners 
      Height          =   330
      Left            =   5205
      TabIndex        =   5
      Top             =   195
      Width           =   3690
      VariousPropertyBits=   750798879
      BorderStyle     =   1
      Size            =   "6509;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label lbl_status 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   315
      Left            =   12450
      TabIndex        =   88
      Top             =   1320
      Width           =   1485
   End
   Begin VB.Label Label64 
      AutoSize        =   -1  'True
      Caption         =   "Status"
      Height          =   195
      Left            =   255
      TabIndex        =   87
      Top             =   225
      Width           =   450
   End
   Begin VB.Label Label58 
      AutoSize        =   -1  'True
      Caption         =   "Recording Personnel"
      Height          =   195
      Left            =   240
      TabIndex        =   85
      Top             =   8985
      Width           =   1485
   End
   Begin MSForms.TextBox txt_rp 
      Height          =   300
      Left            =   1785
      TabIndex        =   35
      Top             =   8925
      Width           =   2910
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "5133;529"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label57 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   195
      Left            =   4785
      TabIndex        =   84
      Top             =   8985
      Width           =   345
   End
   Begin MSForms.TextBox txt_spin 
      Height          =   300
      Left            =   825
      TabIndex        =   28
      Top             =   8100
      Width           =   2295
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4048;529"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00808080&
      Height          =   840
      Left            =   225
      Top             =   8010
      Width           =   13710
   End
   Begin VB.Label Label56 
      BackColor       =   &H00800000&
      Caption         =   "Record of Superseded Assessmet"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   240
      TabIndex        =   83
      Top             =   7785
      Width           =   13710
   End
   Begin VB.Label Label55 
      AutoSize        =   -1  'True
      Caption         =   "PIN"
      Height          =   195
      Left            =   435
      TabIndex        =   82
      Top             =   8160
      Width           =   270
   End
   Begin VB.Label Label54 
      AutoSize        =   -1  'True
      Caption         =   "TD #"
      Height          =   195
      Left            =   3315
      TabIndex        =   81
      Top             =   8160
      Width           =   375
   End
   Begin MSForms.TextBox txt_std 
      Height          =   300
      Left            =   3810
      TabIndex        =   29
      Top             =   8100
      Width           =   1995
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3519;529"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_spav 
      Height          =   300
      Left            =   7845
      TabIndex        =   30
      Top             =   8115
      Width           =   1575
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "2778;529"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label53 
      AutoSize        =   -1  'True
      Caption         =   "Previous Assessed Value"
      Height          =   195
      Left            =   5925
      TabIndex        =   80
      Top             =   8160
      Width           =   1785
   End
   Begin MSForms.TextBox txt_spowner 
      Height          =   300
      Left            =   10725
      TabIndex        =   31
      Top             =   8130
      Width           =   2955
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "5212;529"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label52 
      AutoSize        =   -1  'True
      Caption         =   "Previous Owner"
      Height          =   195
      Left            =   9525
      TabIndex        =   79
      Top             =   8175
      Width           =   1200
   End
   Begin VB.Label Label51 
      AutoSize        =   -1  'True
      Caption         =   "Effictivity of Assessment"
      Height          =   195
      Left            =   435
      TabIndex        =   78
      Top             =   8520
      Width           =   1695
   End
   Begin MSForms.TextBox txt_sqtr 
      Height          =   300
      Left            =   2745
      TabIndex        =   32
      Top             =   8460
      Width           =   375
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "661;529"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_sparea 
      Height          =   300
      Left            =   7845
      TabIndex        =   34
      Top             =   8460
      Visible         =   0   'False
      Width           =   1575
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "2778;529"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label50 
      AutoSize        =   -1  'True
      Caption         =   "Previous Area (sq. m.)"
      Height          =   195
      Left            =   5940
      TabIndex        =   77
      Top             =   8505
      Visible         =   0   'False
      Width           =   1545
   End
   Begin MSForms.TextBox txt_syear 
      Height          =   300
      Left            =   3810
      TabIndex        =   33
      Top             =   8460
      Width           =   660
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "1164;529"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label49 
      AutoSize        =   -1  'True
      Caption         =   "Qtr."
      Height          =   195
      Left            =   2385
      TabIndex        =   76
      Top             =   8520
      Width           =   255
   End
   Begin VB.Label Label48 
      AutoSize        =   -1  'True
      Caption         =   "Year"
      Height          =   195
      Left            =   3315
      TabIndex        =   75
      Top             =   8520
      Width           =   330
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "TD"
      Height          =   195
      Left            =   255
      TabIndex        =   74
      Top             =   1380
      Width           =   225
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "PIN"
      Height          =   195
      Left            =   255
      TabIndex        =   73
      Top             =   615
      Width           =   270
   End
   Begin VB.Label Label47 
      AutoSize        =   -1  'True
      Caption         =   "Date of Entry in the Record of Assessment"
      Height          =   195
      Left            =   225
      TabIndex        =   72
      Top             =   7365
      Width           =   3000
   End
   Begin MSForms.TextBox txt_rpname 
      Height          =   330
      Left            =   4920
      TabIndex        =   27
      Top             =   7320
      Width           =   2685
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4736;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label46 
      AutoSize        =   -1  'True
      Caption         =   "By"
      Height          =   195
      Left            =   4635
      TabIndex        =   71
      Top             =   7380
      Width           =   180
   End
   Begin VB.Label Label45 
      AutoSize        =   -1  'True
      Caption         =   "Memoranda (Press F1 for lookup)"
      Height          =   195
      Left            =   240
      TabIndex        =   70
      Top             =   6270
      Width           =   2340
   End
   Begin MSForms.TextBox txt_memo 
      Height          =   720
      Left            =   240
      TabIndex        =   25
      Top             =   6510
      Width           =   7395
      VariousPropertyBits=   -1400879077
      Size            =   "13044;1270"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label44 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   315
      Left            =   12420
      TabIndex        =   69
      Top             =   6930
      Width           =   345
   End
   Begin VB.Label Label43 
      AutoSize        =   -1  'True
      Caption         =   "Approved by"
      Height          =   195
      Left            =   7770
      TabIndex        =   68
      Top             =   6975
      Width           =   900
   End
   Begin VB.Label Label42 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   315
      Left            =   12420
      TabIndex        =   67
      Top             =   6525
      Width           =   345
   End
   Begin VB.Label Label41 
      AutoSize        =   -1  'True
      Caption         =   "Recommending Approval"
      Height          =   195
      Left            =   7770
      TabIndex        =   66
      Top             =   6600
      Width           =   1785
   End
   Begin VB.Label Label39 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   315
      Left            =   12420
      TabIndex        =   65
      Top             =   6150
      Width           =   345
   End
   Begin VB.Label Label38 
      AutoSize        =   -1  'True
      Caption         =   "Appraised/Assessed by"
      Height          =   195
      Left            =   7770
      TabIndex        =   64
      Top             =   6210
      Width           =   1665
   End
   Begin VB.Label Label37 
      AutoSize        =   -1  'True
      Caption         =   "Effectivity of Assmt. / Reassessment:"
      Height          =   195
      Left            =   2115
      TabIndex        =   63
      Top             =   5925
      Width           =   2625
   End
   Begin MSForms.OptionButton ob_tax 
      Height          =   330
      Left            =   240
      TabIndex        =   15
      Top             =   5850
      Width           =   975
      VariousPropertyBits=   1015023643
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "1720;582"
      Value           =   "0"
      Caption         =   "Taxable"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton ob_ex 
      Height          =   330
      Left            =   1200
      TabIndex        =   16
      Top             =   5865
      Width           =   930
      VariousPropertyBits=   1015023643
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "1640;582"
      Value           =   "0"
      Caption         =   "Exempt"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_qtr 
      Height          =   330
      Left            =   5175
      TabIndex        =   17
      Top             =   5865
      Width           =   360
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "635;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label36 
      AutoSize        =   -1  'True
      Caption         =   "Qtr."
      Height          =   195
      Left            =   4845
      TabIndex        =   62
      Top             =   5925
      Width           =   255
   End
   Begin MSForms.TextBox txt_yr 
      Height          =   330
      Left            =   6030
      TabIndex        =   18
      Top             =   5865
      Width           =   615
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "1085;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label35 
      AutoSize        =   -1  'True
      Caption         =   "Year"
      Height          =   195
      Left            =   5625
      TabIndex        =   61
      Top             =   5925
      Width           =   330
   End
   Begin VB.Label Label34 
      BackColor       =   &H00800000&
      Caption         =   "Property Assessment"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   240
      TabIndex        =   60
      Top             =   4665
      Width           =   13695
   End
   Begin VB.Label Label20 
      BackColor       =   &H00800000&
      Caption         =   "Property Appraisal"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   240
      TabIndex        =   58
      Top             =   2520
      Width           =   12405
   End
   Begin MSForms.TextBox txt_lowner 
      Height          =   330
      Left            =   8010
      TabIndex        =   43
      Top             =   2040
      Width           =   5940
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "10477;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Owner"
      Height          =   195
      Left            =   7425
      TabIndex        =   56
      Top             =   2100
      Width           =   465
   End
   Begin VB.Label Label5 
      BackColor       =   &H00800000&
      Caption         =   "Land Reference"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   7425
      TabIndex        =   55
      Top             =   1740
      Width           =   6525
   End
   Begin MSForms.TextBox txt_proploc 
      Height          =   330
      Left            =   2880
      TabIndex        =   42
      TabStop         =   0   'False
      Top             =   2025
      Width           =   3870
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "6826;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_plstreet 
      Height          =   330
      Left            =   1245
      TabIndex        =   13
      Top             =   2025
      Width           =   1590
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "2805;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "No. / Street"
      Height          =   195
      Left            =   225
      TabIndex        =   54
      Top             =   2100
      Width           =   840
   End
   Begin VB.Label Label40 
      BackColor       =   &H00800000&
      Caption         =   "Property Location"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   240
      TabIndex        =   53
      Top             =   1740
      Width           =   6510
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Owner's Name"
      Height          =   195
      Left            =   4050
      TabIndex        =   52
      Top             =   240
      Width           =   1035
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Address"
      Height          =   195
      Left            =   4050
      TabIndex        =   51
      Top             =   585
      Width           =   570
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      Caption         =   "Tel. No."
      Height          =   195
      Left            =   4050
      TabIndex        =   50
      Top             =   1335
      Width           =   570
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      Caption         =   "TIN"
      Height          =   195
      Left            =   4050
      TabIndex        =   49
      Top             =   960
      Width           =   270
   End
   Begin MSForms.TextBox txt_address 
      Height          =   330
      Left            =   5205
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   570
      Width           =   3690
      VariousPropertyBits=   750798879
      BorderStyle     =   1
      Size            =   "6509;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_telno 
      Height          =   330
      Left            =   5205
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   1290
      Width           =   3690
      VariousPropertyBits=   750798879
      BorderStyle     =   1
      Size            =   "6509;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      Caption         =   "Administrator"
      Height          =   195
      Left            =   9045
      TabIndex        =   48
      Top             =   255
      Width           =   900
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      Caption         =   "Address"
      Height          =   195
      Left            =   9045
      TabIndex        =   47
      Top             =   600
      Width           =   570
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      Caption         =   "TIN"
      Height          =   195
      Left            =   9045
      TabIndex        =   46
      Top             =   975
      Width           =   270
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      Caption         =   "Tel. No."
      Height          =   195
      Left            =   9045
      TabIndex        =   45
      Top             =   1335
      Width           =   570
   End
   Begin MSForms.TextBox txt_admin 
      Height          =   330
      Left            =   10065
      TabIndex        =   9
      Top             =   210
      Width           =   3885
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "6853;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_admintelno 
      Height          =   330
      Left            =   10065
      TabIndex        =   12
      Top             =   1290
      Width           =   2175
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3836;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_adminadd 
      Height          =   330
      Left            =   10065
      TabIndex        =   10
      Top             =   570
      Width           =   3885
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "6853;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_tin 
      Height          =   330
      Left            =   5205
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   930
      Width           =   3690
      VariousPropertyBits=   750798879
      BorderStyle     =   1
      Size            =   "6509;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_admintin 
      Height          =   330
      Left            =   10065
      TabIndex        =   11
      Top             =   930
      Width           =   3885
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "6853;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "T-Code"
      Height          =   195
      Left            =   2505
      TabIndex        =   44
      Top             =   1365
      Width           =   525
   End
   Begin MSForms.TextBox txt_tcode 
      Height          =   330
      Left            =   3090
      TabIndex        =   4
      Top             =   1290
      Width           =   885
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "1561;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_arp 
      Height          =   330
      Left            =   585
      TabIndex        =   3
      Top             =   1305
      Width           =   1875
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3307;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
End
Attribute VB_Name = "frm_MACHINERY"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public pStatus As String

Private Sub cmb_owners_KeyUp(KeyCode As MSForms.ReturnInteger, Shift As Integer)

If KeyCode = 112 Then
    If cmb_status.Text = "Not Owned" Then
        frm_Owners.pOwner = "M"
        frm_Owners.Show 1, Me
    End If
End If

End Sub

Public Sub cmb_status_Click()

Select Case cmb_status.Text
    Case "Owned"
        'txt_pin.Mask = "###.##.####.###.##.####"
        txt_pin.Mask = pMask & ".####.###.##.####"
        txt_opin.Mask = pMask & ".###.##.###.####"
    Case "Not Owned"
        'txt_pin.Mask = "###.##.####.###.(##).####"
        txt_pin.Mask = pMask & ".####.###.(##).####"
        txt_opin.Mask = pMask & ".###.##.(###).####"
End Select

End Sub

Private Sub cmb_status_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmd_delete_Click()

Dim ans As Long

ans = MsgBox("Are you sure you want to delete this record ?", vbOKCancel, "Warning!")

If ans = 1 Then
    Call Del_Trans
    Call txt_arp_LostFocus
    txt_pin.SetFocus
End If

End Sub

Private Sub cmd_dPAppraisaldel_Click()

If fg_PAppraisal.Rows = 2 Then
    fg_PAppraisal.TextMatrix(1, 1) = ""
    fg_PAppraisal.TextMatrix(1, 2) = ""
    fg_PAppraisal.TextMatrix(1, 3) = ""
    fg_PAppraisal.TextMatrix(1, 4) = ""
    fg_PAppraisal.TextMatrix(1, 5) = ""
    fg_PAppraisal.TextMatrix(1, 6) = ""
    fg_PAppraisal.TextMatrix(1, 7) = ""
    fg_PAppraisal.TextMatrix(1, 8) = ""
    fg_PAppraisal.TextMatrix(1, 9) = ""
    fg_PAppraisal.TextMatrix(1, 10) = ""
    fg_PAppraisal.TextMatrix(1, 11) = ""
    fg_PAppraisal.TextMatrix(1, 12) = ""
    fg_PAppraisal.TextMatrix(1, 13) = ""
    fg_PAppraisal.TextMatrix(1, 14) = ""
    fg_PAppraisal.TextMatrix(1, 15) = ""
    fg_PAppraisal.TextMatrix(1, 16) = ""
    fg_PAppraisal.TextMatrix(1, 17) = ""
    fg_PAppraisal.TextMatrix(1, 18) = ""
    fg_PAppraisal.TextMatrix(1, 19) = ""
    fg_PAppraisal.TextMatrix(1, 20) = ""
    fg_PAppraisal.TextMatrix(1, 21) = ""
    fg_PAppraisal.TextMatrix(1, 22) = ""
Else
    fg_PAppraisal.RemoveItem (fg_PAppraisal.Row)
End If

Call Update_PAssessment

End Sub

Private Sub cmd_lkp_Click()
    frm_MACHINERYlkp.Show 1, Me
End Sub

Private Sub cmd_PAppraisal_Click()
    frm_MACHINERYPA.Show 1, Me
End Sub

Private Sub cmd_PAppraisal_GotFocus()
    cmd_PAppraisal.BackColor = vbYellow
End Sub

Private Sub cmd_PAppraisal_LostFocus()
    cmd_PAppraisal.BackColor = cmd_dPAppraisaldel.BackColor
End Sub

Private Sub cmd_save_Click()

Dim RS_Machine As ADODB.Recordset
Dim lflag As Boolean
Dim lCtrlno As Long
Dim i As Long
Dim lmv, lav As Currency

'On Error GoTo ErrSave

lflag = False

If txt_arp.Text <> "" And cmb_owners.Text <> "" And txt_proploc.Text <> "" Then 'And txt_lowner.Text <> "" And fg_PAssessment.TextMatrix(1, 6) <> "" Then

Set RS_Machine = New ADODB.Recordset
RS_Machine.Open "SELECT tblmachinery.m_arp" & _
    " From tblmachinery" & _
    " WHERE (((tblmachinery.m_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If RS_Machine.EOF Then
    If txt_arp.Text <> "" And cmb_owners.Text <> "" Then
        lflag = True
    Else
        MsgBox "Invalid Entries!"
        txt_arp.SetFocus
    End If
End If

Set RS_Machine = Nothing

If lflag = True Then
    Set RS_Machine = New ADODB.Recordset
    RS_Machine.Open "SELECT * FROM tblmachinery" & _
        " WHERE (((tblmachinery.m_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    RS_Machine.AddNew
    RS_Machine("m_pin") = txt_pin.Text
    RS_Machine("m_opin") = txt_opin.Text
    RS_Machine("m_arp") = txt_arp
    RS_Machine("m_tcode") = txt_tcode
    RS_Machine("m_owner") = cmb_owners
    
    If ob_tax.Value = True Then
        RS_Machine("m_tax") = 1
    Else
        RS_Machine("m_tax") = 0
    End If
    
    RS_Machine("m_qtr") = txt_qtr.Text
    RS_Machine("m_yr") = txt_yr.Text
    RS_Machine("m_aa") = dc_aa.Text
    RS_Machine("m_aadate") = IIf(IsDate(txt_aadate.Text), txt_aadate.Text, Null)
    RS_Machine("m_ra") = dc_ra.Text
    RS_Machine("m_radate") = IIf(IsDate(txt_radate.Text), txt_radate.Text, Null)
    RS_Machine("m_ab") = dc_ab.Text
    RS_Machine("m_abdate") = IIf(IsDate(txt_abdate.Text), txt_abdate.Text, Null)
    RS_Machine("m_memo") = txt_memo.Text
    RS_Machine("m_eradate") = IIf(IsDate(txt_eradate.Text), txt_eradate.Text, Null)
    RS_Machine("m_rpname") = txt_rpname.Text
    RS_Machine("m_spin") = txt_spin.Text
    RS_Machine("m_std") = txt_std.Text
    RS_Machine("m_spav") = txt_spav.Text
    RS_Machine("m_spowner") = txt_spowner.Text
    RS_Machine("m_sqtr") = txt_sqtr.Text
    RS_Machine("m_syear") = txt_syear.Text
    RS_Machine("m_sparea") = txt_sparea.Text
    RS_Machine("m_rp") = txt_rp.Text
    RS_Machine("m_rpdate") = IIf(IsDate(txt_rpdate.Text), txt_rpdate.Text, Null)
    RS_Machine("m_user") = pUser
    RS_Machine("m_time") = Now()
    
    'check if cancelled
    If Me.Caption = "Machinery Module (Cancelled)" Then
        RS_Machine("m_status") = "C"
    End If
    
    lmv = 0
    lav = 0
    'update a-value,m-value and area
    lmv = Val(Replace(fg_PAssessment.TextMatrix(fg_PAssessment.Rows - 1, 3), ",", ""))
    lav = Val(Replace(fg_PAssessment.TextMatrix(fg_PAssessment.Rows - 1, 6), ",", ""))

    RS_Machine("m_avalue") = lav
    RS_Machine("m_mvalue") = lmv

    RS_Machine.Update
    
    Set RS_Machine = Nothing
    
    'get control number
    Set RS_Machine = New ADODB.Recordset
    RS_Machine.Open "SELECT tblmachinery.m_arp, tblmachinery.m_pin, tblmachinery.m_ctrlno" & _
        " From tblmachinery" & _
        " WHERE (((tblmachinery.m_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
    
    If Not RS_Machine.EOF Then
        lCtrlno = RS_Machine("m_ctrlno")
    End If
    
    Set RS_Machine = Nothing
    
    'save property appraisal
    Set RS_Machine = New ADODB.Recordset
    RS_Machine.Open "SELECT * FROM tblmachinerypa" & _
        " WHERE (((tblmachinerypa.mpa_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    If fg_PAppraisal.TextMatrix(1, 22) <> "" Then
        For i = 1 To fg_PAppraisal.Rows - 1
            RS_Machine.AddNew
            RS_Machine("mpa_kind") = fg_PAppraisal.TextMatrix(i, 1)
            RS_Machine("mpa_brand") = fg_PAppraisal.TextMatrix(i, 2)
            RS_Machine("mpa_hp") = fg_PAppraisal.TextMatrix(i, 3)
            RS_Machine("mpa_da") = fg_PAppraisal.TextMatrix(i, 4)
            RS_Machine("mpa_condition") = fg_PAppraisal.TextMatrix(i, 5)
            RS_Machine("mpa_ee") = fg_PAppraisal.TextMatrix(i, 6)
            RS_Machine("mpa_er") = fg_PAppraisal.TextMatrix(i, 7)
            RS_Machine("mpa_yi") = fg_PAppraisal.TextMatrix(i, 8)
            RS_Machine("mpa_yio") = fg_PAppraisal.TextMatrix(i, 9)
            RS_Machine("mpa_ocost") = Val(fg_PAppraisal.TextMatrix(i, 10))
            RS_Machine("mpa_cfactor") = Val(fg_PAppraisal.TextMatrix(i, 11))
            RS_Machine("mpa_rcn") = Val(fg_PAppraisal.TextMatrix(i, 12))
            RS_Machine("mpa_nyu") = fg_PAppraisal.TextMatrix(i, 13)
            RS_Machine("mpa_rod") = Val(fg_PAppraisal.TextMatrix(i, 14))
            RS_Machine("mpa_class") = fg_PAppraisal.TextMatrix(i, 15)
            RS_Machine("mpa_tdp") = Val(fg_PAppraisal.TextMatrix(i, 16))
            RS_Machine("mpa_tdv") = Val(fg_PAppraisal.TextMatrix(i, 17))
            RS_Machine("mpa_dvalue") = Val(fg_PAppraisal.TextMatrix(i, 18))
            RS_Machine("mpa_mvalue") = Val(fg_PAppraisal.TextMatrix(i, 19))
            RS_Machine("mpa_ause") = fg_PAppraisal.TextMatrix(i, 20)
            RS_Machine("mpa_alevel") = Val(fg_PAppraisal.TextMatrix(i, 21))
            RS_Machine("mpa_avalue") = Val(fg_PAppraisal.TextMatrix(i, 22))
            RS_Machine("mpa_lnkctrlno") = lCtrlno
            RS_Machine.Update
        Next
    End If
    
    Set RS_Machine = Nothing
    
End If

Call txt_arp_LostFocus

Else
    MsgBox "Invalid Entries!", vbCritical + vbOKOnly, "Warning!"
End If

txt_pin.SetFocus

'ErrSave:
'    MsgBox Err.Description, vbCritical + vbOKOnly

End Sub

Public Sub Taxdec_Print(pmode As String)

Dim xlApp As Excel.Application
Dim xlWB As Excel.Workbook
Dim oSheet As Object
Dim i As Long
Dim lmv As Currency
Dim RS_Sig As ADODB.Recordset

Set xlApp = New Excel.Application
xlApp.Visible = False
Set xlWB = xlApp.Workbooks.Open(App.Path & "\Reports.xls")

If pStatus = "A" Then
    Set oSheet = xlWB.Worksheets(4)
Else
    Set oSheet = xlWB.Worksheets(2)
End If

'If cmd_update.Enabled = True Then

    'update first before printing
'    Call cmd_update_Click

'    Set xlApp = New Excel.Application
'    xlApp.Visible = False
'    Set xlWB = xlApp.Workbooks.Open(App.Path & "\TD2.xls")
'    Set oSheet = xlWB.Worksheets(1)

'Else

'    Set xlApp = New Excel.Application
'    xlApp.Visible = False
'    Set xlWB = xlApp.Workbooks.Open(App.Path & "\TD3.xls")
'    Set oSheet = xlWB.Worksheets(1)

'End If

'check if old or new pin is used
If Right$(txt_pin.Text, 4) <> "____" Then
    oSheet.Range("AH4").Value = txt_pin.Text
Else
    oSheet.Range("AH4").Value = txt_opin.Text
End If

oSheet.Range("I4").Value = txt_arp.Text
'oSheet.Range("AH4").Value = txt_pin.Text
oSheet.Range("I5").Value = cmb_owners.Text
oSheet.Range("I6").Value = txt_address.Text
'oSheet.Range("I7").Value = txt_admin.Text
'oSheet.Range("I8").Value = txt_adminadd.Text
oSheet.Range("AP6").Value = txt_telno.Text
'oSheet.Range("AP8").Value = txt_admintelno.Text
oSheet.Range("L9").Value = txt_proploc.Text

oSheet.Range("AA20").Value = "x"
'oSheet.Range("M23").Value = txt_nstorey.Text
'oSheet.Range("M24").Value = txt_lbldg.Text

If fg_PAssessment.TextMatrix(1, 6) <> "" Then
    oSheet.Range("A28").Value = fg_PAssessment.TextMatrix(1, 1)
    oSheet.Range("M28").Value = fg_PAssessment.TextMatrix(1, 2)
    oSheet.Range("S28").Value = fg_PAssessment.TextMatrix(1, 3)
    oSheet.Range("AB28").Value = fg_PAssessment.TextMatrix(1, 4)
    oSheet.Range("AK28").Value = fg_PAssessment.TextMatrix(1, 5)
    oSheet.Range("AP28").Value = fg_PAssessment.TextMatrix(1, 6)
        
    oSheet.Range("AP31").Value = fg_PAssessment.TextMatrix(1, 6)
    oSheet.Range("S31").Value = fg_PAssessment.TextMatrix(1, 3)
    oSheet.Range("L33").Value = English(Val(Replace(fg_PAssessment.TextMatrix(1, 6), ",", "")))
End If

If ob_tax.Value = True Then
    oSheet.Range("A36").Value = "x"
Else
    oSheet.Range("A37").Value = "x"
End If

If txt_yr.Text <> "" Then oSheet.Range("AS36").Value = txt_yr.Text

If pmode = "TC" Then
    oSheet.Range("AE41").Value = "(SGD) " & UCase(dc_ra.Text)
    oSheet.Range("C43").Value = "(SGD) " & UCase(dc_ab.Text)
Else
    oSheet.Range("AE41").Value = UCase(dc_ra.Text)
    oSheet.Range("C43").Value = UCase(dc_ab.Text)
End If

'get designation
Set RS_Sig = New ADODB.Recordset
RS_Sig.Open "SELECT tblsignatories.sig_name, tblsignatories.sig_da, tblsignatories.sig_db" & _
    " From tblsignatories" & _
    " WHERE (((tblsignatories.sig_name)='" & dc_ab.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Sig.EOF Then
    oSheet.Range("C44").Value = RS_Sig("sig_da")
    oSheet.Range("C45").Value = RS_Sig("sig_db")
End If

Set RS_Sig = New ADODB.Recordset
RS_Sig.Open "SELECT tblsignatories.sig_name, tblsignatories.sig_da, tblsignatories.sig_db" & _
    " From tblsignatories" & _
    " WHERE (((tblsignatories.sig_name)='" & dc_ra.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Sig.EOF Then
    oSheet.Range("AE42").Value = RS_Sig("sig_da")
End If

Set RS_Sig = Nothing

'print date
If txt_radate.Text <> "__/__/____" Then
    oSheet.Range("AS43").Value = txt_radate.Text
End If

If txt_radate.Text <> "__/__/____" Then
    oSheet.Range("S46").Value = txt_abdate.Text
End If

oSheet.Range("H49").Value = txt_spin.Text
oSheet.Range("S48").Value = txt_std.Text
oSheet.Range("AG48").Value = txt_spowner.Text
oSheet.Range("AL49").Value = txt_spav.Text

oSheet.Range("I51").Value = Trim(txt_memo.Text)

'Call xlWB.Save
'Call xlWB.PrintOut
'Call xlWB.Close(False, False)
'Call xlApp.Quit
'Set oSheet = Nothing
'Set xlApp = Nothing
'Set xlWB = Nothing

DeleteFile "c:\tdn.xls"
Call xlWB.SaveAs("c:\tdn.xls")
xlWB.Application.Quit

Set oSheet = Nothing
Set xlApp = Nothing
Set xlWB = Nothing

Set xlApp = New Excel.Application
xlApp.Visible = True
Set xlWB = xlApp.Workbooks.Open("c:\tdn.xls")
'Set oSheet = xlWB.Worksheets(1)

If pStatus = "A" Then
    xlWB.Worksheets(4).PrintPreview
Else
    xlWB.Worksheets(2).PrintPreview
End If

'xlWB.PrintPreview
xlWB.Application.Quit

'Set oSheet = Nothing
Set xlApp = Nothing
Set xlWB = Nothing

End Sub

Private Sub cmd_taxdec_Click()
    Call Taxdec_Print("TN")
    
    'frm_printers.pApp = "M"
    'frm_printers.pPrint = "N"
    'frm_printers.Show 1, Me
End Sub

Private Sub cmd_taxdectc_Click()
    Call Taxdec_Print("TC")
    
    'frm_printers.pApp = "M"
    'frm_printers.pPrint = "TD"
    'frm_printers.Show 1, Me
End Sub

Private Sub cmd_update_Click()

Call Del_Trans
Call cmd_save_Click
Call txt_arp_LostFocus
txt_pin.SetFocus

End Sub

Private Sub Del_Trans()

Dim RS_Del As ADODB.Recordset
Dim lCtrlno As Long

'get control number
Set RS_Del = New ADODB.Recordset
RS_Del.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, tblmachinery.m_ctrlno" & _
    " From tblmachinery" & _
    " WHERE (((tblmachinery.m_pin)='" & txt_pin.Text & "') AND ((tblmachinery.m_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Del.EOF Then lCtrlno = RS_Del("m_ctrlno")

Set RS_Del = Nothing

'delete property appraisal record
Set RS_Del = New ADODB.Recordset
RS_Del.Open "DELETE FROM tblmachinerypa" & _
    " WHERE (((tblmachinerypa.mpa_lnkctrlno)=" & lCtrlno & "))", oCon_Svr, adOpenStatic, adLockOptimistic

Set RS_Del = Nothing

'delete machinery record
Set RS_Del = New ADODB.Recordset
RS_Del.Open "DELETE FROM tblmachinery" & _
    " WHERE (((tblmachinery.m_ctrlno)=" & lCtrlno & "))", oCon_Svr, adOpenStatic, adLockOptimistic

Set RS_Del = Nothing

End Sub

Private Sub dc_aa_KeyPress(KeyAscii As Integer)

Dim llngRet As Long
Dim lstrFind As String
Dim objcb As New ComboClass
  
If KeyAscii >= 33 And KeyAscii <= 126 Then
    If dc_aa.SelLength = 0 Then
       lstrFind = dc_aa.Text & Chr(KeyAscii)
    Else
       lstrFind = Left$(dc_aa.Text, dc_aa.SelStart) & Chr(KeyAscii)
    End If
    llngRet = objcb.WinCBFindString(dc_aa.hwnd, lstrFind, False)
    If llngRet <> -1 Then
       dc_aa.ListIndex = llngRet
       dc_aa.SelStart = Len(lstrFind)
       dc_aa.SelLength = Len(dc_aa.Text) - dc_aa.SelStart
       KeyAscii = 0
    Else
        dc_aa = ""
        dc_aa.SelStart = 0
        dc_aa.SelLength = Len(dc_aa.Text) - dc_aa.SelStart
        KeyAscii = 0
        pOwnerLkp = 1
    End If
End If

If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub dc_aa_KeyUp(KeyCode As Integer, Shift As Integer)

Dim laa, lra, lab As String

If KeyCode = 112 Then
    laa = dc_aa.Text
    lra = dc_ra.Text
    lab = dc_ab.Text
    frm_signatories.Show 1, Me
    Call Populate_Signatories
    
    If laa <> "" Then dc_aa.Text = laa
    If lra <> "" Then dc_ra.Text = lra
    If lab <> "" Then dc_ab.Text = lab
End If

End Sub

Private Sub dc_ab_KeyPress(KeyAscii As Integer)

Dim llngRet As Long
Dim lstrFind As String
Dim objcb As New ComboClass
  
If KeyAscii >= 33 And KeyAscii <= 126 Then
    If dc_ab.SelLength = 0 Then
       lstrFind = dc_ab.Text & Chr(KeyAscii)
    Else
       lstrFind = Left$(dc_ab.Text, dc_ab.SelStart) & Chr(KeyAscii)
    End If
    llngRet = objcb.WinCBFindString(dc_ab.hwnd, lstrFind, False)
    If llngRet <> -1 Then
       dc_ab.ListIndex = llngRet
       dc_ab.SelStart = Len(lstrFind)
       dc_ab.SelLength = Len(dc_ab.Text) - dc_ab.SelStart
       KeyAscii = 0
    Else
        dc_ab = ""
        dc_ab.SelStart = 0
        dc_ab.SelLength = Len(dc_ab.Text) - dc_ab.SelStart
        KeyAscii = 0
        pOwnerLkp = 1
    End If
End If

If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub dc_ra_KeyPress(KeyAscii As Integer)

Dim llngRet As Long
Dim lstrFind As String
Dim objcb As New ComboClass
  
If KeyAscii >= 33 And KeyAscii <= 126 Then
    If dc_ra.SelLength = 0 Then
       lstrFind = dc_ra.Text & Chr(KeyAscii)
    Else
       lstrFind = Left$(dc_ra.Text, dc_ra.SelStart) & Chr(KeyAscii)
    End If
    llngRet = objcb.WinCBFindString(dc_ra.hwnd, lstrFind, False)
    If llngRet <> -1 Then
       dc_ra.ListIndex = llngRet
       dc_ra.SelStart = Len(lstrFind)
       dc_ra.SelLength = Len(dc_ra.Text) - dc_ra.SelStart
       KeyAscii = 0
    Else
        dc_ra = ""
        dc_ra.SelStart = 0
        dc_ra.SelLength = Len(dc_ra.Text) - dc_ra.SelStart
        KeyAscii = 0
        pOwnerLkp = 1
    End If
End If

If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub Form_Load()

Call Get_Init

End Sub

Private Sub Get_Init()

ob_tax.Value = 1

Call Populate_Signatories
Call Populate_PAssessment
Call Populate_PAppraisal

End Sub

Public Sub Update_PAssessment()

Dim i As Long
Dim lmvalue As Currency
Dim lavalue As Currency

If fg_PAppraisal.TextMatrix(1, 22) <> "" Then
    fg_PAssessment.TextMatrix(1, 1) = fg_PAppraisal.TextMatrix(1, 15)
    fg_PAssessment.TextMatrix(1, 4) = fg_PAppraisal.TextMatrix(1, 20)
    fg_PAssessment.TextMatrix(1, 5) = fg_PAppraisal.TextMatrix(1, 21)
    
    For i = 1 To (fg_PAppraisal.Rows - 1)
        lmvalue = lmvalue + Val(fg_PAppraisal.TextMatrix(i, 19))
        lavalue = lavalue + Val(fg_PAppraisal.TextMatrix(i, 22))
    Next
    
    fg_PAssessment.TextMatrix(1, 3) = Format(lmvalue, "##,###,###.00")
    'fg_PAssessment.TextMatrix(1, 6) = Format(lavalue, "##,###,###.00")
    fg_PAssessment.TextMatrix(1, 6) = Format(Nearten(lmvalue * IIf(Val(fg_PAppraisal.TextMatrix(1, 21)) <> 0, (Val(fg_PAppraisal.TextMatrix(1, 21)) / 100), 0)), "###,###,###.00")
Else
    fg_PAssessment.TextMatrix(1, 1) = ""
    fg_PAssessment.TextMatrix(1, 2) = ""
    fg_PAssessment.TextMatrix(1, 3) = ""
    fg_PAssessment.TextMatrix(1, 4) = ""
    fg_PAssessment.TextMatrix(1, 5) = ""
    fg_PAssessment.TextMatrix(1, 6) = ""
End If

End Sub

Private Sub Populate_PAssessment()

fg_PAssessment.Rows = 2
fg_PAssessment.Cols = 7
fg_PAssessment.Clear

fg_PAssessment.ColWidth(0) = 200
fg_PAssessment.ColWidth(1) = 1500
fg_PAssessment.ColWidth(2) = 1500
fg_PAssessment.ColWidth(3) = 1500
fg_PAssessment.ColWidth(4) = 1500
fg_PAssessment.ColWidth(5) = 1500
fg_PAssessment.ColWidth(6) = 1500

fg_PAssessment.TextMatrix(0, 1) = "Classification"
fg_PAssessment.TextMatrix(0, 2) = "Area"
fg_PAssessment.TextMatrix(0, 3) = "Market Value"
fg_PAssessment.TextMatrix(0, 4) = "Actual Use"
fg_PAssessment.TextMatrix(0, 5) = "Assessment Level"
fg_PAssessment.TextMatrix(0, 6) = "Assessed Value"

End Sub

Private Sub Populate_PAppraisal()

fg_PAppraisal.Rows = 2
fg_PAppraisal.Cols = 23
fg_PAppraisal.Clear

fg_PAppraisal.ColWidth(0) = 200
fg_PAppraisal.ColWidth(1) = 4000
fg_PAppraisal.ColWidth(2) = 1000
fg_PAppraisal.ColWidth(3) = 1000
fg_PAppraisal.ColWidth(4) = 1000
fg_PAppraisal.ColWidth(5) = 1000
fg_PAppraisal.ColWidth(6) = 1000
fg_PAppraisal.ColWidth(7) = 1000
fg_PAppraisal.ColWidth(8) = 1000
fg_PAppraisal.ColWidth(9) = 1000
fg_PAppraisal.ColWidth(10) = 1200
fg_PAppraisal.ColWidth(11) = 1200
fg_PAppraisal.ColWidth(12) = 1200
fg_PAppraisal.ColWidth(13) = 1200
fg_PAppraisal.ColWidth(14) = 1200
fg_PAppraisal.ColWidth(15) = 1200
fg_PAppraisal.ColWidth(16) = 1200
fg_PAppraisal.ColWidth(17) = 1200
fg_PAppraisal.ColWidth(18) = 1200
fg_PAppraisal.ColWidth(19) = 1200
fg_PAppraisal.ColWidth(20) = 1200
fg_PAppraisal.ColWidth(21) = 1200
fg_PAppraisal.ColWidth(22) = 1200

fg_PAppraisal.TextMatrix(0, 1) = "Kind of Machinery"
fg_PAppraisal.TextMatrix(0, 2) = "Brand"
fg_PAppraisal.TextMatrix(0, 3) = "Capacity"
fg_PAppraisal.TextMatrix(0, 4) = "D-Acquired"
fg_PAppraisal.TextMatrix(0, 5) = "Condition"
fg_PAppraisal.TextMatrix(0, 6) = "Estimated"
fg_PAppraisal.TextMatrix(0, 7) = "Remaining"
fg_PAppraisal.TextMatrix(0, 8) = "Yr-Instld"
fg_PAppraisal.TextMatrix(0, 9) = "Init-Opt"
fg_PAppraisal.TextMatrix(0, 10) = "Original Cost"
fg_PAppraisal.TextMatrix(0, 11) = "C-Factor"
fg_PAppraisal.TextMatrix(0, 12) = "RCN"
fg_PAppraisal.TextMatrix(0, 13) = "Yr Used"
fg_PAppraisal.TextMatrix(0, 14) = "Rate of Dep."
fg_PAppraisal.TextMatrix(0, 15) = "Classification"
fg_PAppraisal.TextMatrix(0, 16) = "Percent"
fg_PAppraisal.TextMatrix(0, 17) = "Value"
fg_PAppraisal.TextMatrix(0, 18) = "D-Value"
fg_PAppraisal.TextMatrix(0, 19) = "M-Value"
fg_PAppraisal.TextMatrix(0, 20) = "Actual Use"
fg_PAppraisal.TextMatrix(0, 21) = "A-Level"
fg_PAppraisal.TextMatrix(0, 22) = "A-Value"

End Sub

Private Sub Populate_Signatories()

Dim RS_S As ADODB.Recordset

Set RS_S = New ADODB.Recordset
RS_S.Open "SELECT tblsignatories.sig_name, tblsignatories.sig_ctrlno, tblsignatories.sig_code" & _
    " From tblsignatories" & _
    " WHERE (((tblsignatories.sig_code)='AA'))" & _
    " ORDER BY tblsignatories.sig_name", oCon_Svr, adOpenStatic, adLockReadOnly

dc_aa.Clear
Do While Not RS_S.EOF
    dc_aa.AddItem RS_S("sig_name")
    RS_S.MoveNext
Loop

Set RS_S = Nothing

Set RS_S = New ADODB.Recordset
RS_S.Open "SELECT tblsignatories.sig_name, tblsignatories.sig_ctrlno, tblsignatories.sig_code" & _
    " From tblsignatories" & _
    " WHERE (((tblsignatories.sig_code)='RA'))" & _
    " ORDER BY tblsignatories.sig_name", oCon_Svr, adOpenStatic, adLockReadOnly

dc_ra.Clear
Do While Not RS_S.EOF
    dc_ra.AddItem RS_S("sig_name")
    RS_S.MoveNext
Loop

Set RS_S = Nothing

Set RS_S = New ADODB.Recordset
RS_S.Open "SELECT tblsignatories.sig_name, tblsignatories.sig_ctrlno, tblsignatories.sig_code" & _
    " From tblsignatories" & _
    " WHERE (((tblsignatories.sig_code)='PCMA'))" & _
    " ORDER BY tblsignatories.sig_name", oCon_Svr, adOpenStatic, adLockReadOnly

dc_ab.Clear
Do While Not RS_S.EOF
    dc_ab.AddItem RS_S("sig_name")
    RS_S.MoveNext
Loop
Set RS_S = Nothing

End Sub

Private Sub s_Click()

End Sub

Private Sub txt_aadate_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_abdate_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_admin_Change()
    txt_admin.Text = StrConv(txt_admin.Text, vbProperCase)
End Sub

Private Sub txt_arp_Change()
    If cmb_owners.Text <> "" Then
        Call Clear_Fields
    End If
End Sub

Public Sub txt_arp_LostFocus()

Dim lstat As String

'check if used pin is new or old
lstat = "N"
Select Case cmb_status.Text
    Case "Owned"
        If txt_pin.Text = pMask & ".____.___.__.____" Then lstat = "OP"
    Case "Not Owned"
        If txt_pin.Text = pMask & ".____.___.(__).____" Then lstat = "OP"
End Select

Call Clear_Fields
Call Get_Info
Call Get_LandDetails(lstat)
Call Get_Location

End Sub

Private Sub Get_Info()

Dim RS_Machine As ADODB.Recordset
Dim RS_Owner As ADODB.Recordset
Dim RS_Tran As ADODB.Recordset
Dim RS_MPA As ADODB.Recordset
Dim lCtrlno, i As Long

Set RS_Machine = New ADODB.Recordset
RS_Machine.Open "SELECT * FROM tblmachinery" & _
    " WHERE (((tblmachinery.m_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Machine.EOF Then
    If InStr(1, RS_Machine("m_pin"), "(", vbTextCompare) <> 0 Then
        cmb_status.Text = "Not Owned"
        Call cmb_status_Click
        txt_pin.Text = RS_Machine("m_pin")
    Else
        cmb_status.Text = "Owned"
        Call cmb_status_Click
        txt_pin.Text = RS_Machine("m_pin")
    End If
    
    lbl_status.Caption = "Existing"
    cmd_save.Enabled = False
    cmd_update.Enabled = True
    cmd_delete.Enabled = True
    cmd_taxdec.Enabled = True
    cmd_taxdectc.Enabled = True
    
    lCtrlno = RS_Machine("m_ctrlno")
    
    'check if pin and td is in transaction table
    Set RS_Tran = New ADODB.Recordset
    RS_Tran.Open "SELECT tbltrannew.tn_pin, tbltrannew.tn_td" & _
        " From tbltrannew" & _
        " WHERE (((tbltrannew.tn_pin)='" & txt_pin.Text & "') AND ((tbltrannew.tn_td)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
    
    If Not RS_Tran.EOF Then
        cmd_delete.Enabled = False
        txt_tcode.Locked = True
    Else
        cmd_delete.Enabled = True
        txt_tcode.Locked = False
    End If
    
    Set RS_Tran = Nothing
    
    'get status if active or not
    pStatus = RS_Machine("m_status")
    
    If RS_Machine("m_status") = "A" Then
        Me.Caption = "Machinery Module (Active)"
    Else
        Me.Caption = "Machinery Module (Cancelled)"
        cmd_save.Enabled = False
        'cmd_update.Enabled = False
        cmd_delete.Enabled = False
        cmd_taxdec.Enabled = False
        cmd_taxdectc.Enabled = False
    End If
    
    If cmb_status.Text <> "Owned" Then
        'get owner
        Set RS_Owner = New ADODB.Recordset
        RS_Owner.Open "SELECT * FROM tblowner" & _
            " WHERE (((tblowner.ownr_name)='" & RS_Machine("m_owner") & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
    
        If Not RS_Owner.EOF Then
            cmb_owners.Text = RS_Owner("ownr_name")
            txt_address.Text = RS_Owner("ownr_address")
            txt_tin.Text = RS_Owner("ownr_tin")
            txt_telno.Text = RS_Owner("ownr_telno")
        End If
    End If
        
    If IsNull(RS_Machine("m_opin")) Then
        Select Case cmb_status.Text
            Case "Owned"
                txt_opin.Text = pMask & ".___.__.___.____"
            Case "Not Owned"
                txt_opin.Text = pMask & ".___.__.(___).____"
        End Select
    Else
        txt_opin.Text = RS_Machine("m_opin")
    End If
        
    txt_tcode.Text = RS_Machine("m_tcode")
    
    If RS_Machine("m_tax") = 1 Then
        ob_tax.Value = True
    Else
        ob_ex.Value = True
    End If

    txt_qtr.Text = IIf(IsNull(RS_Machine("m_qtr")), "", RS_Machine("m_qtr"))
    txt_yr.Text = IIf(IsNull(RS_Machine("m_yr")), "", RS_Machine("m_yr"))
    dc_aa.Text = IIf(IsNull(RS_Machine("m_aa")), "", RS_Machine("m_aa"))
    txt_aadate.Text = IIf(IsNull(RS_Machine("m_aadate")), "__/__/____", Format(RS_Machine("m_aadate"), "mm/dd/yyyy"))
    dc_ra.Text = IIf(IsNull(RS_Machine("m_ra")), "", RS_Machine("m_ra"))
    txt_radate.Text = IIf(IsNull(RS_Machine("m_radate")), "__/__/____", Format(RS_Machine("m_radate"), "mm/dd/yyyy"))
    dc_ab.Text = IIf(IsNull(RS_Machine("m_ab")), "", RS_Machine("m_ab"))
    txt_abdate.Text = IIf(IsNull(RS_Machine("m_abdate")), "__/__/____", Format(RS_Machine("m_abdate"), "mm/dd/yyyy"))
    txt_memo.Text = IIf(IsNull(RS_Machine("m_memo")), "", RS_Machine("m_memo"))
    txt_eradate.Text = IIf(IsNull(RS_Machine("m_eradate")), "__/__/____", Format(RS_Machine("m_eradate"), "mm/dd/yyyy"))
    txt_rpname.Text = IIf(IsNull(RS_Machine("m_rpname")), "", RS_Machine("m_rpname"))
    txt_spin.Text = IIf(IsNull(RS_Machine("m_spin")), "", RS_Machine("m_spin"))
    txt_std.Text = IIf(IsNull(RS_Machine("m_std")), "", RS_Machine("m_std"))
    txt_spav.Text = IIf(IsNull(RS_Machine("m_spav")), "", RS_Machine("m_spav"))
    txt_spowner.Text = IIf(IsNull(RS_Machine("m_spowner")), "", RS_Machine("m_spowner"))
    txt_sqtr.Text = IIf(IsNull(RS_Machine("m_sqtr")), "", RS_Machine("m_sqtr"))
    txt_syear.Text = IIf(IsNull(RS_Machine("m_syear")), "", RS_Machine("m_syear"))
    txt_sparea.Text = IIf(IsNull(RS_Machine("m_sparea")), "", RS_Machine("m_sparea"))
    txt_rp.Text = IIf(IsNull(RS_Machine("m_rp")), "", RS_Machine("m_rp"))
    txt_rpdate.Text = IIf(IsNull(RS_Machine("m_rpdate")), "__/__/____", Format(RS_Machine("m_rpdate"), "mm/dd/yyyy"))
    
    'get property appraisal
    Set RS_MPA = New ADODB.Recordset
    RS_MPA.Open "SELECT * FROM tblmachinerypa" & _
        " WHERE (((tblmachinerypa.mpa_lnkctrlno)=" & lCtrlno & "))", oCon_Svr, adOpenStatic, adLockReadOnly
    
    i = 1
    Do While Not RS_MPA.EOF
        If fg_PAppraisal.TextMatrix(1, 22) <> "" Then
            fg_PAppraisal.AddItem ""
        End If
        
        fg_PAppraisal.TextMatrix(i, 1) = RS_MPA("mpa_kind")
        fg_PAppraisal.TextMatrix(i, 2) = RS_MPA("mpa_brand")
        fg_PAppraisal.TextMatrix(i, 3) = RS_MPA("mpa_hp")
        fg_PAppraisal.TextMatrix(i, 4) = IIf(IsNull(RS_MPA("mpa_da")), "", RS_MPA("mpa_da"))
        fg_PAppraisal.TextMatrix(i, 5) = RS_MPA("mpa_condition")
        fg_PAppraisal.TextMatrix(i, 6) = RS_MPA("mpa_ee")
        fg_PAppraisal.TextMatrix(i, 7) = RS_MPA("mpa_er")
        fg_PAppraisal.TextMatrix(i, 8) = RS_MPA("mpa_yi")
        fg_PAppraisal.TextMatrix(i, 9) = RS_MPA("mpa_yio")
        fg_PAppraisal.TextMatrix(i, 10) = RS_MPA("mpa_ocost")
        fg_PAppraisal.TextMatrix(i, 11) = RS_MPA("mpa_cfactor")
        fg_PAppraisal.TextMatrix(i, 12) = RS_MPA("mpa_rcn")
        fg_PAppraisal.TextMatrix(i, 13) = RS_MPA("mpa_nyu")
        fg_PAppraisal.TextMatrix(i, 14) = RS_MPA("mpa_rod")
        fg_PAppraisal.TextMatrix(i, 15) = RS_MPA("mpa_class")
        fg_PAppraisal.TextMatrix(i, 16) = RS_MPA("mpa_tdp")
        fg_PAppraisal.TextMatrix(i, 17) = RS_MPA("mpa_tdv")
        fg_PAppraisal.TextMatrix(i, 18) = RS_MPA("mpa_dvalue")
        fg_PAppraisal.TextMatrix(i, 19) = RS_MPA("mpa_mvalue")
        fg_PAppraisal.TextMatrix(i, 20) = RS_MPA("mpa_ause")
        fg_PAppraisal.TextMatrix(i, 21) = RS_MPA("mpa_alevel")
        fg_PAppraisal.TextMatrix(i, 22) = RS_MPA("mpa_avalue")
        
        i = i + 1
        RS_MPA.MoveNext
    Loop
    
    Set RS_MPA = Nothing
    
    Call Update_PAssessment
Else
    lbl_status.Caption = "New"
    cmd_save.Enabled = True
    cmd_update.Enabled = False
    cmd_delete.Enabled = False
    cmd_taxdec.Enabled = False
    cmd_taxdectc.Enabled = False
End If

Set RS_MPA = Nothing
Set RS_Owner = Nothing
Set RS_Machine = Nothing

End Sub

Private Sub Get_Location()

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(txt_pin.Text, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(txt_pin.Text, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(txt_pin.Text, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    txt_proploc.Text = RS_Loc("brgy_desc") & " " & RS_Loc("mun_desc") & " " & RS_Loc("prov_desc")
End If

Set RS_Loc = Nothing

End Sub

Private Sub Get_LocationO()

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(txt_opin.Text, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(txt_opin.Text, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & "0" & Mid$(txt_opin.Text, 8, 3) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    txt_proploc.Text = RS_Loc("brgy_desc") & " " & RS_Loc("mun_desc") & " " & RS_Loc("prov_desc")
End If

Set RS_Loc = Nothing

End Sub

Private Sub Get_LandDetails(pstat As String)

Dim RS_Land As ADODB.Recordset
Dim lPin As String

'If cmb_status.Text = "Owned" Then
'    lpin = Left$(txt_pin.Text, 18)
'Else
'    lpin = Replace(txt_pin.Text, "(", "")
'    lpin = Replace(lpin, ")", "")
'    lpin = Left$(lpin, 18)
'    'lpin = Left$(txt_pin.Text, 16) & Mid$(txt_pin.Text, 18, 2)
'End If

If cmb_status.Text = "Owned" Then
    If pstat = "N" Then
        lPin = Left$(txt_pin.Text, 18)
        Call Get_Location
    Else
        lPin = Left$(txt_opin.Text, 17)
        Call Get_LocationO
    End If
Else
    If pstat = "N" Then
        lPin = Replace(txt_pin.Text, "(", "")
        lPin = Replace(lPin, ")", "")
        lPin = Left$(lPin, 18)
        Call Get_Location
        'lpin = Left$(txt_pin.Text, 16) & Mid$(txt_pin.Text, 18, 2)
    Else
        lPin = Replace(txt_opin.Text, "(", "")
        lPin = Replace(lPin, ")", "")
        lPin = Left$(lPin, 17)
        Call Get_LocationO
        'lpin = Left$(txt_pin.Text, 16) & Mid$(txt_pin.Text, 17, 2)
    End If
End If

'check if pin is in land database
If Len(lPin) = 18 Then
    Set RS_Land = New ADODB.Recordset
    'RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_opin, tblland.lnd_arp, tblowner.ownr_name,tblowner.ownr_address,tblowner.ownr_tin,tblowner.ownr_telno, tblland.lnd_oct, tblland.lnd_lot, tblland.lnd_ctrlno, tblland.lnd_plstreet" & _
    '    " FROM tblland INNER JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    '    " WHERE (((tblland.lnd_pin)='" & lpin & "'))" & _
    '    " ORDER BY tblland.lnd_ctrlno DESC", oCon_Svr, adOpenStatic, adLockReadOnly
        
    RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_opin, tblland.lnd_arp, tblowner.ownr_name, tblowner.ownr_address, tblowner.ownr_tin, tblowner.ownr_telno, tblland.lnd_oct, tblland.lnd_lot, tblland.lnd_ctrlno, tblland.lnd_plstreet, tblland.lnd_status" & _
        " FROM tblland INNER JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
        " WHERE (((tblland.lnd_pin)='" & lPin & "') AND ((tblland.lnd_status)='A'))" & _
        " ORDER BY tblland.lnd_ctrlno DESC", oCon_Svr, adOpenStatic, adLockReadOnly
Else
    Set RS_Land = New ADODB.Recordset
    'RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_opin, tblland.lnd_arp, tblowner.ownr_name,tblowner.ownr_address,tblowner.ownr_tin,tblowner.ownr_telno, tblland.lnd_oct, tblland.lnd_lot, tblland.lnd_ctrlno, tblland.lnd_plstreet" & _
    '    " FROM tblland INNER JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
    '    " WHERE (((tblland.lnd_opin)='" & lpin & "'))" & _
    '    " ORDER BY tblland.lnd_ctrlno DESC", oCon_Svr, adOpenStatic, adLockReadOnly
        
    RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_opin, tblland.lnd_arp, tblowner.ownr_name, tblowner.ownr_address, tblowner.ownr_tin, tblowner.ownr_telno, tblland.lnd_oct, tblland.lnd_lot, tblland.lnd_ctrlno, tblland.lnd_plstreet, tblland.lnd_status" & _
        " FROM tblland INNER JOIN tblowner ON tblland.lnd_ownerid = tblowner.ownr_ctrlno" & _
        " WHERE (((tblland.lnd_opin)='" & lPin & "') AND ((tblland.lnd_status)='A'))" & _
        " ORDER BY tblland.lnd_ctrlno DESC", oCon_Svr, adOpenStatic, adLockReadOnly
End If

If Not RS_Land.EOF Then
    If cmb_status.Text = "Owned" Then
        'txt_lowner.Text = RS_Land("ownr_name")
        cmb_owners.Text = RS_Land("ownr_name")
        txt_address.Text = RS_Land("ownr_address")
        txt_tin.Text = RS_Land("ownr_tin")
        txt_telno.Text = RS_Land("ownr_telno")
    End If
    
    txt_lowner.Text = RS_Land("ownr_name")
    txt_plstreet.Text = RS_Land("lnd_plstreet")
    
    'If cmb_status.Text = "Owned" Then
    '    cmb_owners.Text = RS_Land("ownr_name")
    'End If
'Else
'    txt_pin.SetFocus
End If

Set RS_Land = Nothing

End Sub

Private Sub txt_eradate_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_memo_KeyUp(KeyCode As MSForms.ReturnInteger, Shift As Integer)

If KeyCode = 112 Then
    frm_memoranda.pOwner = "M"
    frm_memoranda.Show 1, Me
    frm_memoranda.dg_memoranda.Row = 1
End If

End Sub

Private Sub txt_opin_GotFocus()
    txt_opin.SelStart = 0
    txt_opin.SelLength = Len(txt_opin.Text)
End Sub

Private Sub txt_opin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_PIN_Change()
    Select Case cmb_status.Text
        Case "Owned"
            txt_opin.Mask = pMask & ".###.##.###.####"
            txt_opin.Text = pMask & ".___.__.___.____"
        Case "Not Owned"
            txt_opin.Mask = pMask & ".###.##.(###).####"
            txt_opin.Text = pMask & ".___.__.(___).____"
    End Select
    
    If cmb_owners.Text <> "" Then
        Call Clear_Fields
    End If
End Sub

Private Sub Clear_Fields()

lbl_status.Caption = ""
Me.Caption = "Machinery Module"

txt_tcode.Locked = False

'txt_arp.Text = ""
'txt_tcode.Text = ""
cmb_owners.Text = ""
txt_address.Text = ""
txt_tin.Text = ""
txt_telno.Text = ""
txt_admin.Text = ""
txt_adminadd.Text = ""
txt_admintin.Text = ""
txt_admintelno.Text = ""
txt_plstreet.Text = ""
txt_proploc.Text = ""
txt_lowner.Text = ""
txt_qtr.Text = ""
txt_yr.Text = ""
dc_aa.Text = ""
'txt_aadate.Text = "__/__/____"
dc_ra.Text = ""
'txt_radate.Text = "__/__/____"
dc_ab.Text = ""
'txt_abdate.Text = "__/__/____"
'txt_memo.Text = ""
'txt_eradate.Text = "__/__/____"
'txt_rpname.Text = ""
txt_spin.Text = ""
'txt_std.Text = ""
txt_spav.Text = ""
txt_spowner.Text = ""
'txt_sqtr.Text = ""
'txt_syear.Text = ""
txt_sparea.Text = ""
'txt_rp.Text = ""
'txt_rpdate.Text = "__/__/____"

cmd_save.Enabled = False
cmd_update.Enabled = False
cmd_delete.Enabled = False

Call Populate_PAssessment
Call Populate_PAppraisal

End Sub

Private Sub txt_pin_GotFocus()
    txt_pin.SelStart = 0
    txt_pin.SelLength = Len(txt_pin.Text)
End Sub

Private Sub txt_PIN_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_radate_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_rpdate_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_spin_GotFocus()

If lbl_status.Caption = "New" Then
    txt_spin.Text = txt_pin.Text
    txt_spowner.Text = cmb_owners
End If

End Sub
