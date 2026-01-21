VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MShflxgd.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frm_LAND 
   Caption         =   "LAND Module"
   ClientHeight    =   9825
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14955
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9825
   ScaleWidth      =   14955
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_save 
      Appearance      =   0  'Flat
      Caption         =   "&Save"
      Enabled         =   0   'False
      Height          =   360
      Left            =   13410
      TabIndex        =   47
      Top             =   9360
      Width           =   1380
   End
   Begin VB.CommandButton cmd_update 
      Appearance      =   0  'Flat
      Caption         =   "&Update"
      Enabled         =   0   'False
      Height          =   360
      Left            =   12030
      TabIndex        =   48
      Top             =   9360
      Width           =   1380
   End
   Begin VB.CommandButton cmd_delete 
      Appearance      =   0  'Flat
      Caption         =   "&Delete"
      Enabled         =   0   'False
      Height          =   360
      Left            =   10665
      TabIndex        =   49
      Top             =   9360
      Width           =   1380
   End
   Begin VB.CommandButton cmd_taxdectc 
      Caption         =   "Print TD (TC)"
      Enabled         =   0   'False
      Height          =   360
      Left            =   9105
      TabIndex        =   51
      Top             =   9360
      Width           =   1575
   End
   Begin VB.CommandButton cmd_taxdec 
      Caption         =   "Print TD"
      Enabled         =   0   'False
      Height          =   360
      Left            =   7740
      TabIndex        =   50
      Top             =   9360
      Width           =   1380
   End
   Begin VB.CommandButton cmd_lkp 
      Caption         =   "@"
      Height          =   675
      Left            =   3165
      TabIndex        =   109
      TabStop         =   0   'False
      Top             =   135
      Width           =   420
   End
   Begin VB.ComboBox dc_aa 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9315
      TabIndex        =   29
      ToolTipText     =   "Press F1 for Lookup"
      Top             =   6600
      Width           =   3705
   End
   Begin VB.ComboBox dc_ra 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9315
      TabIndex        =   31
      Top             =   6975
      Width           =   3705
   End
   Begin VB.ComboBox dc_ab 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9315
      TabIndex        =   33
      Top             =   7365
      Width           =   3705
   End
   Begin VB.CommandButton cmd_oidelete 
      Caption         =   "Delete"
      Height          =   225
      Left            =   13095
      TabIndex        =   85
      Top             =   3060
      Width           =   840
   End
   Begin VB.CommandButton cmd_oiadd 
      Caption         =   "Add"
      Height          =   225
      Left            =   13935
      TabIndex        =   24
      Top             =   3060
      Width           =   840
   End
   Begin VB.CommandButton cmd_ladelete 
      Caption         =   "Delete"
      Height          =   225
      Left            =   5565
      TabIndex        =   83
      Top             =   3060
      Width           =   855
   End
   Begin VB.CommandButton cmd_laadd 
      Caption         =   "Add"
      Height          =   225
      Left            =   6420
      TabIndex        =   23
      Top             =   3060
      Width           =   855
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_VA 
      Height          =   1725
      Left            =   210
      TabIndex        =   82
      Top             =   4650
      Width           =   7065
      _ExtentX        =   12462
      _ExtentY        =   3043
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_OI 
      Height          =   1095
      Left            =   7410
      TabIndex        =   84
      Top             =   3270
      Width           =   7365
      _ExtentX        =   12991
      _ExtentY        =   1931
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSMask.MaskEdBox txt_pin 
      Height          =   330
      Left            =   705
      TabIndex        =   0
      Top             =   135
      Width           =   2025
      _ExtentX        =   3572
      _ExtentY        =   582
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16777215
      MaxLength       =   18
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "###.##.####.###.##"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txt_date 
      Height          =   330
      Left            =   1545
      TabIndex        =   6
      Top             =   1920
      Width           =   2025
      _ExtentX        =   3572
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
      Left            =   3375
      TabIndex        =   36
      Top             =   7755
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
      Height          =   330
      Left            =   5205
      TabIndex        =   46
      Top             =   9360
      Width           =   1230
      _ExtentX        =   2170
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_PA 
      Height          =   1410
      Left            =   7425
      TabIndex        =   90
      Top             =   4680
      Width           =   7365
      _ExtentX        =   12991
      _ExtentY        =   2487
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
      Left            =   13560
      TabIndex        =   30
      Top             =   6600
      Width           =   1230
      _ExtentX        =   2170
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
      Left            =   13560
      TabIndex        =   32
      Top             =   6975
      Width           =   1230
      _ExtentX        =   2170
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
      Left            =   13560
      TabIndex        =   34
      Top             =   7365
      Width           =   1230
      _ExtentX        =   2170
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_LA 
      Height          =   1095
      Left            =   195
      TabIndex        =   108
      Top             =   3270
      Width           =   7080
      _ExtentX        =   12488
      _ExtentY        =   1931
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSMask.MaskEdBox txt_opin 
      Height          =   330
      Left            =   705
      TabIndex        =   2
      Top             =   480
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   582
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16777215
      MaxLength       =   17
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "###.##.###.##.###"
      PromptChar      =   "_"
   End
   Begin MSForms.TextBox txt_arp 
      Height          =   330
      Left            =   1545
      TabIndex        =   3
      Top             =   840
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label50 
      AutoSize        =   -1  'True
      Caption         =   "OPIN"
      Height          =   195
      Left            =   210
      TabIndex        =   110
      Top             =   555
      Width           =   390
   End
   Begin MSForms.TextBox txt_vs 
      Height          =   330
      Left            =   2745
      TabIndex        =   1
      Top             =   135
      Width           =   420
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "741;582"
      SpecialEffect   =   0
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
      FontWeight      =   700
   End
   Begin MSForms.TextBox cmb_owners 
      Height          =   330
      Left            =   4875
      TabIndex        =   10
      ToolTipText     =   "Press F1 for Lookup"
      Top             =   120
      Width           =   3435
      VariousPropertyBits=   750798879
      BorderStyle     =   1
      Size            =   "6059;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_west 
      Height          =   330
      Left            =   9210
      TabIndex        =   21
      Top             =   1230
      Width           =   5565
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "9816;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_plstreet 
      Height          =   330
      Left            =   9210
      TabIndex        =   22
      Top             =   2040
      Width           =   1665
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "2937;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label40 
      BackColor       =   &H00800000&
      Caption         =   "Property Location"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   8550
      TabIndex        =   107
      Top             =   1710
      Width           =   6240
   End
   Begin VB.Shape Shape2 
      BorderColor     =   &H00808080&
      Height          =   555
      Left            =   8550
      Top             =   1935
      Width           =   6240
   End
   Begin VB.Label Label49 
      AutoSize        =   -1  'True
      Caption         =   "Street"
      Height          =   195
      Left            =   8670
      TabIndex        =   106
      Top             =   2100
      Width           =   420
   End
   Begin VB.Label Label48 
      AutoSize        =   -1  'True
      Caption         =   "Year"
      Height          =   195
      Left            =   3330
      TabIndex        =   105
      Top             =   8940
      Width           =   330
   End
   Begin VB.Label Label47 
      AutoSize        =   -1  'True
      Caption         =   "Qtr."
      Height          =   195
      Left            =   2445
      TabIndex        =   104
      Top             =   8955
      Width           =   255
   End
   Begin MSForms.TextBox txt_syear 
      Height          =   330
      Left            =   3825
      TabIndex        =   43
      Top             =   8880
      Width           =   660
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "1164;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label46 
      AutoSize        =   -1  'True
      Caption         =   "Previous Area (sq. m.)"
      Height          =   195
      Left            =   5940
      TabIndex        =   103
      Top             =   8940
      Width           =   1545
   End
   Begin MSForms.TextBox txt_sparea 
      Height          =   330
      Left            =   7860
      TabIndex        =   44
      Top             =   8865
      Width           =   1500
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "2646;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_sqtr 
      Height          =   330
      Left            =   2760
      TabIndex        =   42
      Top             =   8880
      Width           =   375
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "661;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label45 
      AutoSize        =   -1  'True
      Caption         =   "Effictivity of Assessment"
      Height          =   195
      Left            =   450
      TabIndex        =   102
      Top             =   8955
      Width           =   1695
   End
   Begin VB.Label Label44 
      AutoSize        =   -1  'True
      Caption         =   "Previous Owner"
      Height          =   195
      Left            =   9480
      TabIndex        =   101
      Top             =   8580
      Width           =   1200
   End
   Begin MSForms.TextBox txt_spowner 
      Height          =   330
      Left            =   10680
      TabIndex        =   41
      Top             =   8520
      Width           =   3975
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "7011;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label43 
      AutoSize        =   -1  'True
      Caption         =   "Previous Assessed Value"
      Height          =   195
      Left            =   5940
      TabIndex        =   100
      Top             =   8595
      Width           =   1785
   End
   Begin MSForms.TextBox txt_spav 
      Height          =   330
      Left            =   7860
      TabIndex        =   40
      Top             =   8505
      Width           =   1500
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "2646;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_std 
      Height          =   330
      Left            =   3825
      TabIndex        =   39
      Top             =   8520
      Width           =   1995
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3519;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label42 
      AutoSize        =   -1  'True
      Caption         =   "TD #"
      Height          =   195
      Left            =   3330
      TabIndex        =   99
      Top             =   8595
      Width           =   375
   End
   Begin VB.Label Label41 
      AutoSize        =   -1  'True
      Caption         =   "PIN"
      Height          =   195
      Left            =   450
      TabIndex        =   98
      Top             =   8580
      Width           =   270
   End
   Begin VB.Label Label37 
      BackColor       =   &H00800000&
      Caption         =   "Record of Superseded Assessmet"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   255
      TabIndex        =   97
      Top             =   8175
      Width           =   14535
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00808080&
      Height          =   900
      Left            =   255
      Top             =   8400
      Width           =   14535
   End
   Begin MSForms.TextBox txt_spin 
      Height          =   330
      Left            =   840
      TabIndex        =   38
      Top             =   8520
      Width           =   2295
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "4048;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label28 
      AutoSize        =   -1  'True
      Caption         =   "Appraised/Assessed by"
      Height          =   195
      Left            =   7440
      TabIndex        =   96
      Top             =   6645
      Width           =   1665
   End
   Begin VB.Label Label29 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   315
      Left            =   13125
      TabIndex        =   95
      Top             =   6675
      Width           =   345
   End
   Begin VB.Label Label30 
      AutoSize        =   -1  'True
      Caption         =   "Recommending Approval"
      Height          =   195
      Left            =   7440
      TabIndex        =   94
      Top             =   7035
      Width           =   1785
   End
   Begin VB.Label Label31 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   315
      Left            =   13125
      TabIndex        =   93
      Top             =   7035
      Width           =   345
   End
   Begin VB.Label Label32 
      AutoSize        =   -1  'True
      Caption         =   "Approved by"
      Height          =   195
      Left            =   7440
      TabIndex        =   92
      Top             =   7410
      Width           =   900
   End
   Begin VB.Label Label33 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   315
      Left            =   13125
      TabIndex        =   91
      Top             =   7440
      Width           =   345
   End
   Begin MSForms.TextBox txt_proploc 
      Height          =   330
      Left            =   10950
      TabIndex        =   89
      TabStop         =   0   'False
      Top             =   2040
      Width           =   3705
      VariousPropertyBits=   750798879
      BorderStyle     =   1
      Size            =   "6535;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label26 
      AutoSize        =   -1  'True
      Caption         =   "Year"
      Height          =   315
      Left            =   13680
      TabIndex        =   88
      Top             =   6195
      Width           =   330
   End
   Begin MSForms.TextBox txt_yr 
      Height          =   330
      Left            =   14100
      TabIndex        =   28
      Top             =   6135
      Width           =   690
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "1217;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label25 
      AutoSize        =   -1  'True
      Caption         =   "Quarter"
      Height          =   315
      Left            =   12600
      TabIndex        =   87
      Top             =   6210
      Width           =   525
   End
   Begin MSForms.TextBox txt_qtr 
      Height          =   330
      Left            =   13185
      TabIndex        =   27
      Top             =   6135
      Width           =   375
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "661;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_admintin 
      Height          =   330
      Left            =   4875
      TabIndex        =   16
      Top             =   2295
      Width           =   3435
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "6059;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_tin 
      Height          =   330
      Left            =   4875
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   855
      Width           =   3435
      VariousPropertyBits=   750798879
      BorderStyle     =   1
      Size            =   "6059;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton ob_ex 
      Height          =   330
      Left            =   8295
      TabIndex        =   26
      Top             =   6135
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
   Begin MSForms.OptionButton ob_tax 
      Height          =   330
      Left            =   7425
      TabIndex        =   25
      Top             =   6135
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
      Left            =   13215
      TabIndex        =   86
      Top             =   2640
      Width           =   1485
   End
   Begin MSForms.TextBox txt_adminadd 
      Height          =   330
      Left            =   4875
      TabIndex        =   15
      Top             =   1935
      Width           =   3435
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "6059;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label39 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   195
      Left            =   4800
      TabIndex        =   81
      Top             =   9420
      Width           =   345
   End
   Begin MSForms.TextBox txt_rp 
      Height          =   330
      Left            =   1800
      TabIndex        =   45
      Top             =   9360
      Width           =   2910
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "5133;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label38 
      AutoSize        =   -1  'True
      Caption         =   "Recording Personnel"
      Height          =   195
      Left            =   255
      TabIndex        =   80
      Top             =   9420
      Width           =   1485
   End
   Begin VB.Label Label36 
      AutoSize        =   -1  'True
      Caption         =   "By"
      Height          =   195
      Left            =   4665
      TabIndex        =   79
      Top             =   7815
      Width           =   180
   End
   Begin MSForms.TextBox txt_rpname 
      Height          =   330
      Left            =   4935
      TabIndex        =   37
      Top             =   7755
      Width           =   4410
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "7779;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label35 
      AutoSize        =   -1  'True
      Caption         =   "Date of Entry in the Record of Assessment"
      Height          =   195
      Left            =   255
      TabIndex        =   78
      Top             =   7800
      Width           =   3000
   End
   Begin MSForms.TextBox txt_memo 
      Height          =   1065
      Left            =   240
      TabIndex        =   35
      ToolTipText     =   "Press F1 for Lookup"
      Top             =   6645
      Width           =   7050
      VariousPropertyBits=   -1400879077
      Size            =   "12435;1879"
      SpecialEffect   =   3
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label34 
      AutoSize        =   -1  'True
      Caption         =   "Memoranda (Press F1 for lookup)"
      Height          =   195
      Left            =   225
      TabIndex        =   77
      Top             =   6420
      Width           =   2340
   End
   Begin VB.Label Label27 
      AutoSize        =   -1  'True
      Caption         =   "Effectivity of Assessment / Reassessment:"
      Height          =   195
      Left            =   9510
      TabIndex        =   76
      Top             =   6210
      Width           =   3000
   End
   Begin VB.Label Label24 
      BackColor       =   &H00800000&
      Caption         =   "Property Assessment"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   7425
      TabIndex        =   75
      Top             =   4455
      Width           =   7365
   End
   Begin VB.Label Label23 
      BackColor       =   &H00800000&
      Caption         =   "Market Value"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   210
      TabIndex        =   74
      Top             =   4440
      Width           =   7065
   End
   Begin VB.Label Label22 
      BackColor       =   &H00800000&
      Caption         =   "Other Improvements"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   7410
      TabIndex        =   73
      Top             =   3060
      Width           =   7365
   End
   Begin VB.Label Label21 
      BackColor       =   &H00800000&
      Caption         =   "Land Appraisal"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   195
      TabIndex        =   72
      Top             =   3060
      Width           =   7050
   End
   Begin MSForms.TextBox txt_south 
      Height          =   330
      Left            =   9210
      TabIndex        =   20
      Top             =   870
      Width           =   5565
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "9816;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_east 
      Height          =   330
      Left            =   9210
      TabIndex        =   19
      Top             =   510
      Width           =   5565
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "9816;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_north 
      Height          =   330
      Left            =   9210
      TabIndex        =   18
      Top             =   135
      Width           =   5565
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "9816;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label20 
      AutoSize        =   -1  'True
      Caption         =   "West"
      Height          =   195
      Left            =   8580
      TabIndex        =   71
      Top             =   1350
      Width           =   375
   End
   Begin VB.Label Label19 
      AutoSize        =   -1  'True
      Caption         =   "South"
      Height          =   195
      Left            =   8580
      TabIndex        =   70
      Top             =   960
      Width           =   420
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      Caption         =   "East"
      Height          =   195
      Left            =   8580
      TabIndex        =   69
      Top             =   585
      Width           =   315
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      Caption         =   "North"
      Height          =   195
      Left            =   8580
      TabIndex        =   68
      Top             =   210
      Width           =   390
   End
   Begin MSForms.TextBox txt_admintelno 
      Height          =   330
      Left            =   4875
      TabIndex        =   17
      Top             =   2655
      Width           =   3435
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "6059;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_admin 
      Height          =   330
      Left            =   4875
      TabIndex        =   14
      Top             =   1575
      Width           =   3435
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "6059;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      Caption         =   "Tel. No."
      Height          =   195
      Left            =   3750
      TabIndex        =   67
      Top             =   2730
      Width           =   570
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      Caption         =   "TIN"
      Height          =   195
      Left            =   3750
      TabIndex        =   66
      Top             =   2370
      Width           =   270
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      Caption         =   "Address"
      Height          =   195
      Left            =   3750
      TabIndex        =   65
      Top             =   1995
      Width           =   570
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      Caption         =   "Administrator"
      Height          =   195
      Left            =   3750
      TabIndex        =   64
      Top             =   1650
      Width           =   900
   End
   Begin MSForms.TextBox txt_telno 
      Height          =   330
      Left            =   4875
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   1215
      Width           =   3435
      VariousPropertyBits=   750798879
      BorderStyle     =   1
      Size            =   "6059;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_address 
      Height          =   330
      Left            =   4875
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   495
      Width           =   3435
      VariousPropertyBits=   750798879
      BorderStyle     =   1
      Size            =   "6059;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_oct 
      Height          =   330
      Left            =   1545
      TabIndex        =   5
      Top             =   1560
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_blk 
      Height          =   330
      Left            =   2385
      TabIndex        =   9
      Top             =   2655
      Width           =   1185
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "2090;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_lot 
      Height          =   330
      Left            =   705
      TabIndex        =   8
      Top             =   2655
      Width           =   1185
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "2090;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_survey 
      Height          =   330
      Left            =   1545
      TabIndex        =   7
      Top             =   2280
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_tcode 
      Height          =   330
      Left            =   1545
      TabIndex        =   4
      Top             =   1200
      Width           =   2025
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3572;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      Caption         =   "TIN"
      Height          =   195
      Left            =   3750
      TabIndex        =   63
      Top             =   915
      Width           =   270
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      Caption         =   "Tel. No."
      Height          =   195
      Left            =   3750
      TabIndex        =   62
      Top             =   1290
      Width           =   570
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Address"
      Height          =   195
      Left            =   3750
      TabIndex        =   61
      Top             =   540
      Width           =   570
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Owner's Name"
      Height          =   195
      Left            =   3750
      TabIndex        =   60
      Top             =   195
      Width           =   1035
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Blk #"
      Height          =   195
      Left            =   1965
      TabIndex        =   59
      Top             =   2730
      Width           =   375
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Lot #"
      Height          =   195
      Left            =   210
      TabIndex        =   58
      Top             =   2730
      Width           =   375
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Survey #"
      Height          =   195
      Left            =   210
      TabIndex        =   57
      Top             =   2340
      Width           =   645
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Dated"
      Height          =   195
      Left            =   210
      TabIndex        =   56
      Top             =   1995
      Width           =   435
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "OCT/TCT #"
      Height          =   195
      Left            =   210
      TabIndex        =   55
      Top             =   1650
      Width           =   870
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "TD / ARP #"
      Height          =   195
      Left            =   210
      TabIndex        =   54
      Top             =   900
      Width           =   870
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Transaction Code"
      Height          =   195
      Left            =   210
      TabIndex        =   53
      Top             =   1245
      Width           =   1260
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "PIN"
      Height          =   195
      Left            =   210
      TabIndex        =   52
      Top             =   225
      Width           =   270
   End
End
Attribute VB_Name = "frm_LAND"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public pStatus As String

Private Sub cmb_owners_KeyUp(KeyCode As MSForms.ReturnInteger, Shift As Integer)

If KeyCode = 112 Then
    frm_Owners.pOwner = "L"
    frm_Owners.Show 1, Me
End If

End Sub

Private Sub cmd_delete_Click()

Dim ans As Long

ans = MsgBox("Are you sure you want to delete this record ?", vbOKCancel, "Warning!")

If ans = 1 Then
    Call Del_Trans
    Call Clear_Fields
    txt_pin.SetFocus
End If

End Sub

Private Sub Del_Trans()

Dim RS_Land, RS_LandB As ADODB.Recordset
Dim lCtrlno As Long

'get ctrlno
Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_ctrlno" & _
    " From tblland" & _
    " WHERE (((tblland.lnd_pin)='" & txt_pin.Text & "') AND ((tblland.lnd_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Land.EOF Then

    lCtrlno = RS_Land("lnd_ctrlno")

    Set RS_LandB = New ADODB.Recordset
    RS_LandB.Open "DELETE FROM tbllandladtl" & _
        " WHERE (((tbllandladtl.la_lnkctrlno)=" & lCtrlno & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    Set RS_LandB = Nothing
    
    Set RS_LandB = New ADODB.Recordset
    RS_LandB.Open "DELETE FROM tbllandoidtl" & _
        " WHERE (((tbllandoidtl.oi_lnkctrlno)=" & lCtrlno & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    Set RS_LandB = Nothing
    
    Set RS_LandB = New ADODB.Recordset
    RS_LandB.Open "DELETE FROM tblland" & _
        " WHERE (((tblland.lnd_ctrlno)=" & lCtrlno & "))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    Set RS_LandB = Nothing

End If

Set RS_Land = Nothing

End Sub

Private Sub cmd_laadd_Click()
    frm_LANDLA.Show 1, Me
End Sub

Private Sub cmd_laadd_GotFocus()
    cmd_laadd.BackColor = vbYellow
End Sub

Private Sub cmd_laadd_LostFocus()
    cmd_laadd.BackColor = cmd_ladelete.BackColor
End Sub

Private Sub cmd_ladelete_Click()

Dim i, lrow, ans As Long

ans = MsgBox("Delete selected record?", vbYesNo, "Warning!")

If ans = 6 Then
    lrow = Val(Right(fg_LA.TextMatrix(fg_LA.Row, 0), 2))
    For i = 1 To 13
        pa_LA(lrow, i) = ""
    Next
    
    'fg_LA.RemoveItem (fg_LA.Row)
    'fg_LA.AddItem ""
    
    Call Modify_Grids
    
End If

End Sub

Private Sub cmd_lkp_Click()

frm_LANDlkp.Show 1, Me

End Sub

Private Sub cmd_oiadd_Click()
    frm_LANDOI.Show 1, Me
End Sub

Public Sub Get_PAssTot()

Dim i As Long
Dim mv, av As Currency

For i = 1 To 4
    mv = mv + Val(fg_PA.TextMatrix(i, 2))
    av = av + Val(fg_PA.TextMatrix(i, 4))
Next

fg_PA.TextMatrix(5, 2) = Format(Round(mv, 2), "##,###,###.00")
fg_PA.TextMatrix(5, 4) = Format(Round(av, 2), "##,###,###.00")

End Sub


Public Sub Get_VAdjTot()

Dim i As Long
Dim lp, lm As Currency

For i = 1 To 4
    lp = lp + Val(fg_VA.TextMatrix(i, 3))
    lm = lm + Val(fg_VA.TextMatrix(i, 5))
Next

fg_VA.TextMatrix(5, 3) = Format(Round(lp, 2), "##,###,###.00")
fg_VA.TextMatrix(5, 5) = Format(Round(lm, 2), "##,###,###.00")

End Sub

Private Sub cmd_oiadd_GotFocus()

cmd_oiadd.BackColor = vbYellow

End Sub

Private Sub cmd_oiadd_LostFocus()

cmd_oiadd.BackColor = cmd_oidelete.BackColor

End Sub

Private Sub cmd_oidelete_Click()

Dim i, lrow, ans As Long

ans = MsgBox("Delete selected record?", vbYesNo, "Warning!")

If ans = 6 Then
    
    If fg_OI.TextMatrix(fg_OI.Row, 1) <> "" Then
        lrow = Val(Right(fg_OI.TextMatrix(fg_OI.Row, 0), 2))
        For i = 1 To 10
            pa_OI(lrow, i) = ""
        Next

        Call Modify_Grids
    End If

End If

End Sub

Private Sub cmd_save_Click()

Dim RS_Land As ADODB.Recordset
Dim RS_Owner As ADODB.Recordset
Dim RS_LandLA As ADODB.Recordset
Dim lCtrlno, i, lOwnerid As Long
Dim RS_PIN As ADODB.Recordset
Dim lav, lmv, la As Currency

'On Error GoTo ErrSave

Set RS_PIN = New ADODB.Recordset
RS_PIN.Open "SELECT tblland.lnd_arp" & _
    " From tblland" & _
    " WHERE (((tblland.lnd_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If RS_PIN.EOF Then

If txt_arp.Text <> "" And cmb_owners.Text <> "" And txt_proploc.Text <> "" Then 'And fg_PA.TextMatrix(1, 6) <> "" Or chk_rrow.Value = 1 Then

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT *" & _
    " From tblland" & _
    " WHERE (((tblland.lnd_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

RS_Land.AddNew
RS_Land("lnd_pin") = txt_pin.Text
RS_Land("lnd_opin") = txt_opin.Text
RS_Land("lnd_vs") = txt_vs.Text
RS_Land("lnd_tcode") = txt_tcode.Text
RS_Land("lnd_arp") = txt_arp.Text
RS_Land("lnd_oct") = txt_oct.Text
RS_Land("lnd_date") = IIf(IsDate(txt_date.Text), txt_date.Text, Null)
RS_Land("lnd_survey") = txt_survey.Text
RS_Land("lnd_lot") = txt_lot.Text
RS_Land("lnd_blk") = txt_blk.Text

Set RS_Owner = New ADODB.Recordset
RS_Owner.Open "SELECT tblowner.ownr_name, tblowner.ownr_ctrlno" & _
    " From tblowner" & _
    " WHERE (((tblowner.ownr_name)='" & cmb_owners.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Owner.EOF Then
    RS_Land("lnd_ownerid") = RS_Owner("ownr_ctrlno")
    lOwnerid = RS_Owner("ownr_ctrlno")
End If

RS_Land("lnd_admin") = txt_admin.Text
RS_Land("lnd_adminadd") = txt_adminadd.Text
RS_Land("lnd_admintin") = txt_admintin.Text
RS_Land("lnd_admintelno") = txt_admintelno.Text
RS_Land("lnd_north") = txt_north.Text
RS_Land("lnd_east") = txt_east.Text
RS_Land("lnd_south") = txt_south.Text
RS_Land("lnd_west") = txt_west.Text
RS_Land("lnd_plstreet") = txt_plstreet.Text

If ob_tax.Value = True Then
    RS_Land("lnd_tax") = 1
Else
    RS_Land("lnd_tax") = 0
End If

RS_Land("lnd_qtr") = txt_qtr.Text
RS_Land("lnd_yr") = txt_yr.Text
RS_Land("lnd_aa") = dc_aa.Text
RS_Land("lnd_aadate") = IIf(IsDate(txt_aadate.Text), txt_aadate.Text, Null)
RS_Land("lnd_ra") = dc_ra.Text
RS_Land("lnd_radate") = IIf(IsDate(txt_radate.Text), txt_radate.Text, Null)
RS_Land("lnd_ab") = dc_ab.Text
RS_Land("lnd_abdate") = IIf(IsDate(txt_abdate.Text), txt_abdate.Text, Null)
RS_Land("lnd_memo") = txt_memo.Text
RS_Land("lnd_eradate") = IIf(IsDate(txt_eradate.Text), txt_eradate.Text, Null)
RS_Land("lnd_rpname") = txt_rpname.Text
RS_Land("lnd_spin") = txt_spin.Text
RS_Land("lnd_std") = txt_std.Text
RS_Land("lnd_spav") = txt_spav.Text
RS_Land("lnd_spowner") = txt_spowner.Text
RS_Land("lnd_sqtr") = txt_sqtr.Text
RS_Land("lnd_syear") = txt_syear.Text
RS_Land("lnd_sparea") = txt_sparea.Text
RS_Land("lnd_rp") = txt_rp.Text
RS_Land("lnd_rpdate") = IIf(IsDate(txt_rpdate.Text), txt_rpdate.Text, Null)
RS_Land("lnd_user") = pUser
RS_Land("lnd_time") = Now()

'If chk_rrow.Value = 1 Then
'    RS_Land("lnd_rrow") = -1
'Else
'    RS_Land("lnd_rrow") = 0
'End If

'check if cancelled
If Me.Caption = "LAND Module (Cancelled)" Then
    RS_Land("lnd_status") = "C"
End If

lmv = 0
la = 0
lav = 0
'update a-value,m-value and area
For i = 1 To fg_PA.Rows - 2
    lmv = lmv + Val(Replace(fg_PA.TextMatrix(i, 3), ",", ""))
    la = la + Val(Replace(fg_PA.TextMatrix(i, 2), ",", ""))
Next

lav = Val(Replace(fg_PA.TextMatrix(fg_PA.Rows - 1, 6), ",", ""))

RS_Land("lnd_avalue") = lav
RS_Land("lnd_mvalue") = lmv
RS_Land("lnd_area") = la

RS_Land.Update

Set RS_Owner = Nothing
Set RS_Land = Nothing

'get control number
Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT tblland.lnd_ctrlno, tblland.lnd_arp" & _
    " From tblland" & _
    " WHERE (((tblland.lnd_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Land.EOF Then lCtrlno = RS_Land("lnd_ctrlno")

Set RS_Land = Nothing

'append land appraisal database
Set RS_LandLA = New ADODB.Recordset
RS_LandLA.Open "SELECT *" & _
    " From tbllandladtl" & _
    " WHERE (((tbllandladtl.la_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

For i = 1 To 50
    If pa_LA(i, 1) <> "" Then
        RS_LandLA.AddNew
        RS_LandLA("la_lnkctrlno") = lCtrlno
        RS_LandLA("la_class") = pa_LA(i, 1)
        RS_LandLA("la_sclass") = pa_LA(i, 2)
        RS_LandLA("la_area") = pa_LA(i, 3)
        RS_LandLA("la_uvalue") = pa_LA(i, 4)
        RS_LandLA("la_bmarketvalue") = pa_LA(i, 5)
        RS_LandLA("la_afactors") = pa_LA(i, 6)
        RS_LandLA("la_padj") = Val(pa_LA(i, 7))
        RS_LandLA("la_vadj") = Val(pa_LA(i, 8))
        RS_LandLA("la_mvalue") = pa_LA(i, 9)
        RS_LandLA("la_actualuse") = pa_LA(i, 10)
        RS_LandLA("la_alevel") = Val(pa_LA(i, 11))
        RS_LandLA("la_avalue") = pa_LA(i, 12)
        If pa_LA(i, 13) <> "" Then
            RS_LandLA("la_corner") = pa_LA(i, 13)
        End If
        RS_LandLA.Update
    End If
Next

Set RS_LandLA = Nothing

'append other improvements database
Set RS_LandLA = New ADODB.Recordset
RS_LandLA.Open "SELECT *" & _
    " From tbllandoidtl" & _
    " WHERE (((tbllandoidtl.oi_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

For i = 1 To 50
    If pa_OI(i, 1) <> "" Then
        RS_LandLA.AddNew
        RS_LandLA("oi_lnkctrlno") = lCtrlno
        RS_LandLA("oi_kind") = pa_OI(i, 1)
        RS_LandLA("oi_total") = pa_OI(i, 2)
        RS_LandLA("oi_uvalue") = pa_OI(i, 3)
        RS_LandLA("oi_bmarketvalue") = pa_OI(i, 4)
        RS_LandLA("oi_afactors") = pa_OI(i, 5)
        RS_LandLA("oi_padj") = Val(pa_OI(i, 6))
        RS_LandLA("oi_vadj") = Val(pa_OI(i, 7))
        RS_LandLA("oi_mvalue") = pa_OI(i, 8)
        RS_LandLA("oi_alevel") = Val(pa_OI(i, 9))
        RS_LandLA("oi_avalue") = pa_OI(i, 10)
        RS_LandLA.Update
    End If
Next

Set RS_LandLA = Nothing

'Call Check_Owned(lownerid)
Call Clear_Fields
txt_pin.SetFocus
'Call txt_pin_LostFocus

Else
    MsgBox "Invalid Entries!", vbCritical + vbOKOnly, "Warning!"
End If

End If

txt_pin.SetFocus

Set RS_PIN = Nothing

End Sub

Private Sub Check_Owned(pOwnerID As Long)

Dim RS_Building As ADODB.Recordset
Dim RS_BuildingA As ADODB.Recordset
Dim RS_Machinery As ADODB.Recordset
Dim RS_MachineryA As ADODB.Recordset

Set RS_Building = New ADODB.Recordset
RS_Building.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, LENGTH(b_pin) AS ref, tblbuilding.b_ownerid" & _
    " From tblbuilding" & _
    " WHERE (((tblbuilding.b_pin) Like '" & txt_pin.Text & "%') AND ((LENGTH(b_pin))=23))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Building.EOF
    Set RS_BuildingA = New ADODB.Recordset
    RS_BuildingA.Open "UPDATE tblbuilding SET tblbuilding.b_ownerid = " & pOwnerID & _
        " WHERE (((tblbuilding.b_arp)='" & RS_Building("b_arp") & "'))", oCon_Svr, adOpenStatic, adLockOptimistic
    
    Set RS_BuildingA = Nothing
    
    RS_Building.MoveNext
Loop

Set RS_BuildingA = Nothing
Set RS_Building = Nothing

Set RS_Machinery = New ADODB.Recordset
RS_Machinery.Open "SELECT tblmachinery.m_pin, tblmachinery.m_arp, LENGTH(m_pin) AS ref, tblowner.ownr_ctrlno" & _
    " FROM tblmachinery INNER JOIN tblowner ON tblmachinery.m_owner = tblowner.ownr_name" & _
    " WHERE (((tblmachinery.m_pin) Like '" & txt_pin.Text & "%') AND ((LENGTH(m_pin))=23))", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Machinery.EOF
    Set RS_MachineryA = New ADODB.Recordset
    RS_MachineryA.Open "UPDATE tblmachinery SET tblmachinery.m_owner = '" & cmb_owners.Text & "'" & _
        " WHERE (((tblmachinery.m_arp)='" & RS_Machinery("m_arp") & "'))", oCon_Svr, adOpenStatic, adLockOptimistic

    RS_Machinery.MoveNext
Loop

Set RS_MachineryA = Nothing
Set RS_Machinery = Nothing

End Sub

Public Sub Taxdec_Print(pmode As String)

Dim xlApp As Excel.Application
Dim xlWB As Excel.Workbook
Dim oSheet As Object
Dim i As Long
Dim lmv As Currency
Dim RS_Sig As ADODB.Recordset
Dim RS_Class As ADODB.Recordset
Dim RS_Tran As ADODB.Recordset
Dim lTTD, lTPIN As String

Set xlApp = New Excel.Application
xlApp.Visible = False
Set xlWB = xlApp.Workbooks.Open(App.Path & "\Reports.xls")

If pStatus = "A" Then
    Set oSheet = xlWB.Worksheets(4)
Else
    Set oSheet = xlWB.Worksheets(2)
End If

'If cmd_update.Enabled = True Then
    
'    Set oSheet = xlWB.Worksheets(4)
    
    'update first before printing
    'Call cmd_update_Click

'    Set xlApp = New Excel.Application
'    xlApp.Visible = False
'    'xlApp.Visible = True
'    Set xlWB = xlApp.Workbooks.Open(App.Path & "\TD2.xls")
'    Set oSheet = xlWB.Worksheets(1)

'Else
'    Set oSheet = xlWB.Worksheets(2)
    
'    Set xlApp = New Excel.Application
'    xlApp.Visible = False
'    'xlApp.Visible = True
'    Set xlWB = xlApp.Workbooks.Open(App.Path & "\TD3.xls")
'    Set oSheet = xlWB.Worksheets(1)
    
'End If

'check if old or new pin is used
If Right$(txt_pin.Text, 2) <> "__" Then
    oSheet.Range("AH4").Value = txt_pin.Text
Else
    oSheet.Range("AH4").Value = txt_opin.Text
End If

oSheet.Range("I4").Value = txt_arp.Text
oSheet.Range("I5").Value = cmb_owners.Text
oSheet.Range("I6").Value = txt_address.Text
oSheet.Range("I7").Value = txt_admin.Text
oSheet.Range("I8").Value = txt_adminadd.Text
'oSheet.Range("I4").Value = txt_tin.Text
oSheet.Range("AP6").Value = txt_telno.Text
'oSheet.Range("I6").Value = txt_admintin.Text
oSheet.Range("AP8").Value = txt_admintelno.Text
oSheet.Range("L9").Value = txt_proploc.Text
oSheet.Range("G11").Value = txt_oct.Text
oSheet.Range("G12").Value = IIf(txt_date.Text <> "__/__/____", txt_date.Text, "")
oSheet.Range("AG10").Value = txt_survey.Text
oSheet.Range("AG11").Value = txt_lot.Text
oSheet.Range("AG12").Value = txt_blk.Text
oSheet.Range("G14").Value = txt_north.Text
oSheet.Range("G15").Value = txt_east.Text
oSheet.Range("AE14").Value = txt_south.Text
oSheet.Range("AE15").Value = txt_west.Text

oSheet.Range("A20").Value = "x"

If fg_PA.TextMatrix(1, 6) <> "" Then
    'If (fg_PA.Rows - 1) > 2 Then
        For i = 1 To (fg_PA.Rows - 2)
            'check if hectares
            Set RS_Class = New ADODB.Recordset
            RS_Class.Open "SELECT tblclassification.c_desc, tblclassification.c_measure" & _
                " From tblclassification" & _
                " WHERE (((tblclassification.c_desc)='" & fg_PA.TextMatrix(i, 1) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
        
            If Not RS_Class.EOF Then
                If RS_Class("c_measure") = "H" Then
                    oSheet.Range("M" & (28 + (i - 1))).Value = Format((fg_PA.TextMatrix(i, 2) / 10000), "###,###,###.0000")
                Else
                    oSheet.Range("M" & (28 + (i - 1))).Value = Format(fg_PA.TextMatrix(i, 2), "###,###,###")
                End If
            End If
            
            Set RS_Class = Nothing
            
            oSheet.Range("A" & (28 + (i - 1))).Value = fg_PA.TextMatrix(i, 1)
            oSheet.Range("S" & (28 + (i - 1))).Value = fg_PA.TextMatrix(i, 3)
            oSheet.Range("AB" & (28 + (i - 1))).Value = fg_PA.TextMatrix(i, 4)
            oSheet.Range("AK" & (28 + (i - 1))).Value = fg_PA.TextMatrix(i, 5)
            oSheet.Range("AP" & (28 + (i - 1))).Value = fg_PA.TextMatrix(i, 6)
            lmv = lmv + Val(Replace(fg_PA.TextMatrix(i, 3), ",", ""))
        Next
        
        oSheet.Range("AP31").Value = fg_PA.TextMatrix((fg_PA.Rows - 1), 6)
        oSheet.Range("S31").Value = Format(lmv, "##,###,###.00")
        oSheet.Range("L33").Value = English(Val(Replace(fg_PA.TextMatrix((fg_PA.Rows - 1), 6), ",", "")))
    'Else
    '    'check if hectares
    '    Set RS_Class = New ADODB.Recordset
    '    RS_Class.Open "SELECT tblclassification.c_desc, tblclassification.c_measure" & _
    '        " From tblclassification" & _
    '        " WHERE (((tblclassification.c_desc)='" & fg_PA.TextMatrix(1, 1) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
    '
    '    If Not RS_Class.EOF Then
    '        If RS_Class("c_measure") = "H" Then
    '            oSheet.Range("M28").Value = Format((fg_PA.TextMatrix(1, 2) / 10000), "############.0000")
    '        Else
    '            oSheet.Range("M28").Value = fg_PA.TextMatrix(1, 2)
    '        End If
    '    End If
    '
    '    oSheet.Range("A28").Value = fg_PA.TextMatrix(1, 1)
    '    'oSheet.Range("M28").Value = fg_PA.TextMatrix(1, 2)
    '    oSheet.Range("S28").Value = fg_PA.TextMatrix(1, 3)
    '    oSheet.Range("AB28").Value = fg_PA.TextMatrix(1, 4)
    '    oSheet.Range("AK28").Value = fg_PA.TextMatrix(1, 5)
    '    oSheet.Range("AP28").Value = fg_PA.TextMatrix(1, 6)
    '
    '    oSheet.Range("AP31").Value = fg_PA.TextMatrix(2, 6)
    '    oSheet.Range("S31").Value = fg_PA.TextMatrix(1, 3)
    '    oSheet.Range("L33").Value = English(Val(Replace(fg_PA.TextMatrix(2, 6), ",", "")))
    'End If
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

Set RS_Class = Nothing
Set RS_Sig = Nothing

'print date
If txt_radate.Text <> "__/__/____" Then
    oSheet.Range("AS43").Value = txt_radate.Text
End If

If txt_abdate.Text <> "__/__/____" Then
    oSheet.Range("S46").Value = txt_abdate.Text
End If

oSheet.Range("H49").Value = txt_spin.Text
oSheet.Range("S48").Value = txt_std.Text
oSheet.Range("AG48").Value = txt_spowner.Text
oSheet.Range("AL49").Value = txt_spav.Text

oSheet.Range("I51").Value = Trim(txt_memo.Text)

'populate cacelled box
If pStatus = "C" Then
    'Set RS_Tran = New ADODB.Recordset
    'RS_Tran.Open "SELECT tbltransactions.tran_date, tbltranold.to_pin, tbltranold.to_td, tbltrannew.tn_pin, tbltrannew.tn_td" & _
    '    " FROM (tbltransactions INNER JOIN tbltranold ON tbltransactions.tran_ctrlno = tbltranold.to_lnkctrlno) INNER JOIN tbltrannew ON tbltransactions.tran_ctrlno = tbltrannew.tn_lnkctrlno" & _
    '    " WHERE (((tbltranold.to_pin)='" & txt_pin.Text & "') AND ((tbltranold.to_td)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly
    
    'Do While Not RS_Tran.EOF
    '    lTTD = lTTD & " / " & RS_Tran("tn_td")
    '    lTPIN = lTPIN & " / " & RS_Tran("tn_pin")
    '    RS_Tran.MoveNext
    'Loop
    
    Set RS_Tran = New ADODB.Recordset
    RS_Tran.Open "SELECT tblland.lnd_std, tblland.lnd_pin, tblland.lnd_arp" & _
        " From tblland" & _
        " WHERE (((tblland.lnd_std) Like '%" & txt_arp.Text & "%'))", oCon_Svr, adOpenStatic, adLockReadOnly
    
    Do While Not RS_Tran.EOF
        lTTD = lTTD & " / " & RS_Tran("lnd_arp")
        lTPIN = lTPIN & " / " & RS_Tran("lnd_pin")
        RS_Tran.MoveNext
    Loop
    
    oSheet.Range("R37").Value = lTTD
    oSheet.Range("R38").Value = lTPIN
End If

Set RS_Tran = Nothing

'Call xlWB.Save
DeleteFile "c:\tdn.xls" 'App.Path & "\tdn.xls"
'DeleteFile App.Path & "\tdn.xls"
Call xlWB.SaveAs("c:\tdn.xls") 'App.Path & "\tdn.xls")
'Call xlWB.SaveAs(App.Path & "\tdn.xls") 'App.Path & "\tdn.xls")
xlWB.Application.Quit
'Call xlWB.PrintOut

'xlWB.PrintPreview
'xlWB.Application.Quit

'Call xlWB.Close(False, False)
'Call xlApp.Quit

Set oSheet = Nothing
Set xlApp = Nothing
Set xlWB = Nothing

Set xlApp = New Excel.Application
xlApp.Visible = True
Set xlWB = xlApp.Workbooks.Open("c:\tdn.xls") 'App.Path & "\tdn.xls")
'Set xlWB = xlApp.Workbooks.Open(App.Path & "\tdn.xls")

If pStatus = "A" Then
    xlWB.Worksheets(4).PrintPreview
Else
    xlWB.Worksheets(2).PrintPreview
End If

'xlWB.Worksheets(4).PrintPreview
'xlWB.PrintPreview
xlWB.Application.Quit

'Set oSheet = Nothing
Set xlApp = Nothing
Set xlWB = Nothing

End Sub

Private Sub cmd_taxdec_Click()
    Call Taxdec_Print("TN")
    
    'frm_printers.pApp = "L"
    'frm_printers.pPrint = "N"
    'frm_printers.Show 1, Me
End Sub

Private Sub cmd_taxdectc_Click()
    'frm_printers.pApp = "L"
    'frm_printers.pPrint = "TD"
    'frm_printers.Show 1, Me
    
    Call Taxdec_Print("TC")
End Sub

Private Sub cmd_update_Click()

If txt_arp.Text <> "" And cmb_owners.Text <> "" And txt_proploc.Text <> "" Then 'And fg_PA.TextMatrix(1, 6) <> "" Or chk_rrow.Value = 1 Then
    Call Del_Trans
    Call cmd_save_Click
    Call txt_arp_LostFocus
Else
    MsgBox "Invalid Entries!", vbCritical + vbOKOnly, "Warning!"
End If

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
txt_pin.Mask = pMask & ".####.###.##"
txt_opin.Mask = pMask & ".###.##.###"
'txt_pin.Text = pMask & ".0001.001.01"

End Sub

Private Sub Get_Init()

Dim i As Long

'txt_date.Text = Format(Now(), "mm/dd/yyyy")
ob_tax.Value = 1

'Call Populate_Owners
Call Populate_Signatories
Call Populate_Grids

End Sub

Public Sub Modify_Grids()

Dim i, ii, iii, Flag, lclass As Long
Dim lAP() As String
Dim loibmv, loimv, loial, lpatot As Currency
Dim RS_Class As ADODB.Recordset

On Error Resume Next

'get tot class
Set RS_Class = New ADODB.Recordset
RS_Class.Open "SELECT Count(tblclassification.c_ctrlno) AS ctot" & _
    " FROM tblclassification", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Class.EOF Then
    lclass = RS_Class("ctot")
    ReDim lAP(RS_Class("ctot"), 6)
End If

Set RS_Class = Nothing

'populate temp array
Set RS_Class = New ADODB.Recordset
RS_Class.Open "SELECT tblclassification.c_desc" & _
    " From tblclassification" & _
    " ORDER BY tblclassification.c_desc", oCon_Svr, adOpenStatic, adLockReadOnly

'lclass = RS_Class.RecordCount
'MsgBox lclass
'ReDim lAP(lclass, 6)

i = 1
Do While Not RS_Class.EOF
    lAP(i, 1) = RS_Class("c_desc")
    i = i + 1
    RS_Class.MoveNext
Loop

Set RS_Class = Nothing

'Call Clear_Grids
Call Populate_Grids

ii = 1
'land appraisal
For i = 1 To 50
    If pa_LA(i, 1) <> "" Then
        If ii <> 1 Then
            fg_LA.AddItem ""
            fg_VA.AddItem ""
        End If
        'populate land appraisal
        fg_LA.TextMatrix(ii, 0) = Space(5) & Format(i, "00")
        fg_LA.TextMatrix(ii, 1) = pa_LA(i, 1)
        fg_LA.TextMatrix(ii, 2) = pa_LA(i, 2)
        If pa_LA(i, 13) <> "" Then fg_LA.TextMatrix(ii, 3) = pa_LA(i, 13)
        fg_LA.TextMatrix(ii, 4) = pa_LA(i, 3)
        fg_LA.TextMatrix(ii, 5) = pa_LA(i, 4)
        fg_LA.TextMatrix(ii, 6) = Format(pa_LA(i, 5), "##,###,###.00")
        
        'populate market value
        fg_VA.TextMatrix(ii, 1) = Format(pa_LA(i, 5), "##,###,###.00")
        fg_VA.TextMatrix(ii, 2) = pa_LA(i, 6)
        fg_VA.TextMatrix(ii, 3) = pa_LA(i, 7)
        fg_VA.TextMatrix(ii, 4) = Format(pa_LA(i, 8), "##,###,###.00")
        fg_VA.TextMatrix(ii, 5) = Format(pa_LA(i, 9), "##,###,###.00")
        
        ii = ii + 1
        
        'check lap array for updating
        For iii = 1 To lclass
            If lAP(iii, 1) = pa_LA(i, 1) Then
                lAP(iii, 2) = Val(lAP(iii, 2)) + Val(pa_LA(i, 3))
                lAP(iii, 3) = Val(lAP(iii, 3)) + Val(pa_LA(i, 9))
                lAP(iii, 4) = pa_LA(i, 10)
                lAP(iii, 5) = pa_LA(i, 11)
                lAP(iii, 6) = Val(lAP(iii, 6)) + Val(pa_LA(i, 12))
                Exit For
            End If
        Next
    End If
Next

ii = 1
'other improvements
For i = 1 To 50
    If pa_OI(i, 1) <> "" Then
        If fg_OI.TextMatrix(1, 1) <> "" Then fg_OI.AddItem ""
        fg_OI.TextMatrix(ii, 0) = Space(5) & Format(i, "00")
        fg_OI.TextMatrix(ii, 1) = pa_OI(i, 1)
        fg_OI.TextMatrix(ii, 2) = pa_OI(i, 2)
        fg_OI.TextMatrix(ii, 3) = pa_OI(i, 3)
        fg_OI.TextMatrix(ii, 4) = Format(pa_OI(i, 4), "##,###,###.00")
        loibmv = loibmv + Val(pa_OI(i, 4))
        loimv = loimv + Val(pa_OI(i, 8))
        loial = loial + Val(pa_OI(i, 10))
        ii = ii + 1
    End If
Next

'add total for other improvements
If loibmv <> 0 Then
    fg_OI.AddItem ""
    fg_OI.TextMatrix((fg_OI.Rows - 1), 4) = Format(loibmv, "##,###,###.00")
End If

'add market value for other improvements
If loibmv <> 0 Then
    fg_VA.AddItem ""
    fg_VA.TextMatrix((fg_VA.Rows - 1), 1) = Format(loibmv, "##,###,###.00")
    fg_VA.TextMatrix((fg_VA.Rows - 1), 2) = pa_OI(1, 5)
    fg_VA.TextMatrix((fg_VA.Rows - 1), 3) = pa_OI(1, 6)
    fg_VA.TextMatrix((fg_VA.Rows - 1), 4) = Format(pa_OI(1, 7), "##,###,###.00")
    fg_VA.TextMatrix((fg_VA.Rows - 1), 5) = Format(loimv, "##,###,###.00")
End If

'add property assessment for other improvements
lAP(1, 3) = Val(lAP(1, 3)) + loimv
lAP(1, 6) = Val(lAP(1, 6)) + loial

i = 1
For iii = 1 To lclass
    'MsgBox lAP(iii, 1) & " : " & lAP(iii, 3)
    If Val(lAP(iii, 3)) <> 0 Then
        
        If i <> 1 Then fg_PA.AddItem ""
                
        fg_PA.TextMatrix(i, 1) = lAP(iii, 1)
        fg_PA.TextMatrix(i, 2) = lAP(iii, 2)
        fg_PA.TextMatrix(i, 3) = Format(lAP(iii, 3), "##,###,###.00")
        fg_PA.TextMatrix(i, 4) = lAP(iii, 4)
        fg_PA.TextMatrix(i, 5) = lAP(iii, 5)
        fg_PA.TextMatrix(i, 6) = Nearten(Val(lAP(iii, 3)) * (lAP(iii, 5) / 100)) 'Format(lAP(iii, 6), "##,###,###.00")
        lpatot = lpatot + Nearten(Val(lAP(iii, 3)) * (lAP(iii, 5) / 100))
        
        i = i + 1
    End If
Next

'add totals for property assessment
fg_PA.AddItem ""
'old fg_PA.TextMatrix((fg_PA.Rows - 1), 6) = Format(lpatot, "##,###,###.00")
fg_PA.TextMatrix((fg_PA.Rows - 1), 6) = Format(lpatot, "##,###,###.00")

'Call Get_Totals

End Sub

Public Sub Get_Totals()

Dim i As Long
Dim lArea, lmvalue, lPassess As Currency

For i = 1 To 4
    lArea = lArea + Val(fg_PA.TextMatrix(i, 2))
    lmvalue = lmvalue + Val(fg_PA.TextMatrix(i, 3))
    lPassess = lPassess + Val(fg_PA.TextMatrix(i, 6))
Next

fg_PA.TextMatrix(5, 2) = Format(lArea, "##,###,###")
fg_PA.TextMatrix(5, 3) = Format(lmvalue, "##,###,###.00")
fg_PA.TextMatrix(5, 6) = Format(lPassess, "##,###,###.00")

End Sub

Private Sub Populate_Owners()

Dim RS_Owners As ADODB.Recordset

cmb_owners.Clear

Set RS_Owners = New ADODB.Recordset
RS_Owners.Open "SELECT tblowner.ownr_name, tblowner.ownr_ctrlno" & _
    " From tblowner" & _
    " ORDER BY tblowner.ownr_name", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_Owners.EOF

    cmb_owners.AddItem RS_Owners("ownr_name")

    RS_Owners.MoveNext
Loop

Set RS_Owners = Nothing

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

Private Sub Populate_Grids()

fg_LA.Rows = 2
fg_LA.Cols = 7
fg_LA.Clear

fg_LA.ColWidth(0) = 200
fg_LA.ColWidth(1) = 1500
fg_LA.ColWidth(2) = 1500
fg_LA.ColWidth(3) = 800
fg_LA.ColWidth(4) = 1000
fg_LA.ColWidth(5) = 1000
fg_LA.ColWidth(6) = 1500

fg_LA.TextMatrix(0, 1) = "Classification"
fg_LA.TextMatrix(0, 2) = "Sub-Classification"
fg_LA.TextMatrix(0, 3) = "Corner"
fg_LA.TextMatrix(0, 4) = "Area (sq. m.)"
fg_LA.TextMatrix(0, 5) = "Unit Value"
fg_LA.TextMatrix(0, 6) = "Base Market Value"

fg_OI.Rows = 2
fg_OI.Cols = 5
fg_OI.Clear

fg_OI.ColWidth(0) = 200
fg_OI.ColWidth(1) = 2000
fg_OI.ColWidth(2) = 1200
fg_OI.ColWidth(3) = 1000
fg_OI.ColWidth(4) = 1500

fg_OI.TextMatrix(0, 1) = "Kind"
fg_OI.TextMatrix(0, 2) = "Total Number"
fg_OI.TextMatrix(0, 3) = "Unit Value"
fg_OI.TextMatrix(0, 4) = "Base Market Value"

fg_VA.Rows = 2
fg_VA.Cols = 6
fg_VA.Clear

fg_VA.ColWidth(0) = 200
fg_VA.ColWidth(1) = 1500
fg_VA.ColWidth(2) = 1500
fg_VA.ColWidth(3) = 1100
fg_VA.ColWidth(4) = 1200
fg_VA.ColWidth(5) = 2000

fg_VA.TextMatrix(0, 1) = "Base Market Value"
fg_VA.TextMatrix(0, 2) = "Adjustment Factors"
fg_VA.TextMatrix(0, 3) = "% Adjustment"
fg_VA.TextMatrix(0, 4) = "V. Adjustment"
fg_VA.TextMatrix(0, 5) = "Market Value"

'fg_VA.TextMatrix(5, 2) = "Total"

fg_PA.Rows = 2
fg_PA.Cols = 7
fg_PA.Clear

fg_PA.ColWidth(0) = 200
fg_PA.ColWidth(1) = 1500
fg_PA.ColWidth(2) = 1000
fg_PA.ColWidth(3) = 1500
fg_PA.ColWidth(4) = 1500
fg_PA.ColWidth(5) = 700
fg_PA.ColWidth(6) = 1500


fg_PA.TextMatrix(0, 1) = "Classification"
fg_PA.TextMatrix(0, 2) = "Area (sq. m.)"
fg_PA.TextMatrix(0, 3) = "Market Value"
fg_PA.TextMatrix(0, 4) = "Actual Use"
fg_PA.TextMatrix(0, 5) = "A. Level"
fg_PA.TextMatrix(0, 6) = "Assessed Value"

'fg_PA.TextMatrix(5, 1) = "Total"
'fg_PA.TextMatrix(5, 3) = "Total"

End Sub

Private Sub ob_ex_KeyPress(KeyAscii As MSForms.ReturnInteger)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub ob_tax_KeyPress(KeyAscii As MSForms.ReturnInteger)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub


Private Sub txt_aadate_GotFocus()
txt_aadate.SelStart = 0
txt_aadate.SelLength = Len(txt_aadate.Text)
End Sub

Private Sub txt_aadate_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_abdate_GotFocus()
txt_abdate.SelStart = 0
txt_abdate.SelLength = Len(txt_abdate.Text)
End Sub

Private Sub txt_abdate_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_address_Change()
    txt_address.Text = StrConv(txt_address.Text, vbProperCase)
End Sub

Private Sub txt_admin_Change()
    txt_admin.Text = StrConv(txt_admin.Text, vbProperCase)
End Sub

Private Sub txt_adminadd_Change()
    txt_adminadd.Text = StrConv(txt_adminadd.Text, vbProperCase)
End Sub

Private Sub txt_arp_Change()
    txt_arp.Text = StrConv(txt_arp.Text, vbUpperCase)
    
    If cmb_owners.Text <> "" Then
        Call Clear_Fields
    End If
End Sub

Public Sub txt_arp_LostFocus()

Dim RS_PIN As ADODB.Recordset

Set RS_PIN = New ADODB.Recordset
RS_PIN.Open "SELECT * FROM tblland" & _
    " WHERE (((tblland.lnd_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If RS_PIN.EOF Then
    lbl_status.Caption = "New"
    cmd_update.Enabled = False
    cmd_delete.Enabled = False
    cmd_save.Enabled = True
    cmd_taxdec.Enabled = False
    cmd_taxdectc.Enabled = False
Else
    txt_pin.Text = RS_PIN("lnd_pin")
    lbl_status.Caption = "Existing"
    cmd_update.Enabled = True
    cmd_delete.Enabled = True
    cmd_save.Enabled = False
    cmd_taxdec.Enabled = True
    cmd_taxdectc.Enabled = True
    Call Get_Info
    Call frm_LAND.Modify_Grids
    'Call Get_Totals
End If

Set RS_PIN = Nothing

If Right$(txt_pin.Text, 11) <> "____.___.__" Then
    Call Get_Location
Else
    Call Get_LocationOLD
End If

End Sub

Private Sub txt_date_GotFocus()
    txt_date.SelStart = 0
    txt_date.SelLength = Len(txt_date.Text)
End Sub

Private Sub txt_date_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_east_Change()
    'txt_east.Text = StrConv(txt_east.Text, vbUpperCase)
    If Len(txt_east.Text) > 70 Then
        txt_east.Text = Left$(txt_east.Text, 70)
    End If
End Sub

Private Sub txt_eradate_GotFocus()
txt_eradate.SelStart = 0
txt_eradate.SelLength = Len(txt_eradate.Text)
End Sub

Private Sub txt_eradate_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_memo_KeyUp(KeyCode As MSForms.ReturnInteger, Shift As Integer)
    If KeyCode = 112 Then
        'pOwnerLkp = 1
        'frm_LANDMLIST.Show 1, Me
        frm_memoranda.pOwner = "L"
        frm_memoranda.Show 1, Me
    End If
End Sub

Private Sub txt_north_Change()
    'txt_north.Text = StrConv(txt_north.Text, vbUpperCase)
    If Len(txt_north.Text) > 70 Then
        txt_north.Text = Left$(txt_north.Text, 70)
    End If
End Sub

Private Sub txt_oct_Change()
    txt_oct.Text = StrConv(txt_oct.Text, vbUpperCase)
End Sub

Private Sub txt_opin_GotFocus()
    txt_opin.SelStart = 0
    txt_opin.SelLength = Len(txt_opin.Text)
End Sub

Private Sub txt_opin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_PIN_Change()
    If cmb_owners.Text <> "" Then
        Call Clear_Fields
    End If
    'txt_opin.Text = pMask & ".___.__.___"
End Sub

Private Sub Clear_Fields()

Dim i, ii As Long

txt_tcode.Locked = False
'chk_rrow.Value = 0

'txt_opin.Text = pMask & ".___.__.___"
'txt_tcode.Text = ""
'txt_arp.Text = ""
'txt_vs.Text = ""
txt_oct.Text = ""
txt_date.Text = "__/__/____"
txt_survey.Text = ""
txt_lot.Text = ""
txt_blk.Text = ""

cmb_owners.Text = ""
txt_address.Text = ""
txt_tin.Text = ""
txt_telno.Text = ""

txt_admin.Text = ""
txt_adminadd.Text = ""
txt_admintin.Text = ""
txt_admintelno.Text = ""
txt_north.Text = ""
txt_east.Text = ""
txt_south.Text = ""
txt_west.Text = ""
txt_plstreet.Text = ""

ob_tax.Value = True

'txt_qtr.Text = ""
'txt_yr.Text = ""
'dc_aa.Text = ""
'txt_aadate.Text = "__/__/____"
'dc_ra.Text = ""
'txt_radate.Text = "__/__/____"
'dc_ab.Text = ""
'txt_abdate.Text = "__/__/____"
txt_memo.Text = ""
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

txt_proploc.Text = ""
lbl_status.Caption = ""
Me.Caption = "LAND Module"

'Call Clear_Grids
Call Populate_Grids

cmd_save.Enabled = False
cmd_update.Enabled = False
cmd_delete.Enabled = False

'clear array
For i = 1 To 50
    For ii = 1 To 13
        pa_LA(i, ii) = ""
    Next
Next

For i = 1 To 50
    For ii = 1 To 10
        pa_OI(i, ii) = ""
    Next
Next

End Sub

Private Sub txt_pin_GotFocus()
    txt_pin.SelStart = 0
    txt_pin.SelLength = Len(txt_pin.Text)
End Sub

Private Sub txt_PIN_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Get_Info()

Dim RS_Land, RS_Owner, RS_Details, RS_Tran As ADODB.Recordset
Dim lCtrlno, i As Long

'Set RS_Land = New ADODB.Recordset
'RS_Land.Open "SELECT * FROM tblland WHERE (((tblland.lnd_pin)='" & txt_pin.Text & "') AND ((tblland.lnd_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

Set RS_Land = New ADODB.Recordset
RS_Land.Open "SELECT * FROM tblland" & _
    " WHERE (((tblland.lnd_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Land.EOF Then
    lCtrlno = RS_Land("lnd_ctrlno")
    
    'txt_pin.Text = RS_Land("lnd_pin")
    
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
    pStatus = RS_Land("lnd_status")
    
    If RS_Land("lnd_status") = "A" Then
        Me.Caption = "LAND Module (Active)"
    Else
        Me.Caption = "LAND Module (Cancelled)"
        cmd_save.Enabled = False
        'cmd_update.Enabled = False
        cmd_update.Enabled = True
        cmd_delete.Enabled = False
        cmd_taxdec.Enabled = True
        cmd_taxdectc.Enabled = True
    End If
    
    'check if road right of way
    'If RS_Land("lnd_rrow") <> 0 Then
    '    chk_rrow.Value = 1
    'End If
    
    'txt_pin.Text = RS_Land("lnd_pin")
    If IsNull(RS_Land("lnd_vs")) Then
        txt_vs.Text = ""
    Else
        txt_vs.Text = RS_Land("lnd_vs")
    End If
    
    If Not IsNull(RS_Land("lnd_opin")) Then
        txt_opin.Text = RS_Land("lnd_opin")
    Else
        txt_opin.Text = pMask & ".___.__.___"
    End If
    
    txt_tcode.Text = RS_Land("lnd_tcode")
    txt_arp.Text = RS_Land("lnd_arp")
    txt_oct.Text = IIf(IsNull(RS_Land("lnd_oct")), "", RS_Land("lnd_oct"))
    txt_date.Text = IIf(IsNull(RS_Land("lnd_date")), "__/__/____", Format(RS_Land("lnd_date"), "mm/dd/yyyy"))
    txt_survey.Text = IIf(IsNull(RS_Land("lnd_survey")), "", RS_Land("lnd_survey"))
    txt_lot.Text = IIf(IsNull(RS_Land("lnd_lot")), "", RS_Land("lnd_lot"))
    txt_blk.Text = IIf(IsNull(RS_Land("lnd_blk")), "", RS_Land("lnd_blk"))

    Set RS_Owner = New ADODB.Recordset
    RS_Owner.Open "SELECT *" & _
        " From tblowner" & _
        " WHERE (((tblowner.ownr_ctrlno)=" & RS_Land("lnd_ownerid") & "))", oCon_Svr, adOpenStatic, adLockReadOnly

    If Not RS_Owner.EOF Then
        cmb_owners.Text = RS_Owner("ownr_name")
        txt_address.Text = RS_Owner("ownr_address")
        txt_tin.Text = IIf(IsNull(RS_Owner("ownr_tin")), "", RS_Owner("ownr_tin"))
        txt_telno.Text = IIf(IsNull(RS_Owner("ownr_telno")), "", RS_Owner("ownr_telno"))
        'Call cmb_owners_LostFocus
    End If
    
    Set RS_Owner = Nothing

    txt_admin.Text = IIf(IsNull(RS_Land("lnd_admin")), "", RS_Land("lnd_admin"))
    txt_adminadd.Text = IIf(IsNull(RS_Land("lnd_adminadd")), "", RS_Land("lnd_adminadd"))
    txt_admintin.Text = IIf(IsNull(RS_Land("lnd_admintin")), "", RS_Land("lnd_admintin"))
    txt_admintelno.Text = IIf(IsNull(RS_Land("lnd_admintelno")), "", RS_Land("lnd_admintelno"))
    txt_north.Text = IIf(IsNull(RS_Land("lnd_north")), "", RS_Land("lnd_north"))
    txt_east.Text = IIf(IsNull(RS_Land("lnd_east")), "", RS_Land("lnd_east"))
    txt_south.Text = IIf(IsNull(RS_Land("lnd_south")), "", RS_Land("lnd_south"))
    txt_west.Text = IIf(IsNull(RS_Land("lnd_west")), "", RS_Land("lnd_west"))
    txt_plstreet.Text = IIf(IsNull(RS_Land("lnd_plstreet")), "", RS_Land("lnd_plstreet"))

    If RS_Land("lnd_tax") <> 0 Then
        ob_tax.Value = True
    Else
        ob_ex.Value = True
    End If

    txt_qtr.Text = IIf(IsNull(RS_Land("lnd_qtr")), "", RS_Land("lnd_qtr"))
    txt_yr.Text = IIf(IsNull(RS_Land("lnd_yr")), "", RS_Land("lnd_yr"))
    dc_aa.Text = IIf(IsNull(RS_Land("lnd_aa")), "", RS_Land("lnd_aa"))
    txt_aadate.Text = IIf(IsNull(RS_Land("lnd_aadate")), "__/__/____", Format(RS_Land("lnd_aadate"), "mm/dd/yyyy"))
    dc_ra.Text = IIf(IsNull(RS_Land("lnd_ra")), "", RS_Land("lnd_ra"))
    txt_radate.Text = IIf(IsNull(RS_Land("lnd_radate")), "__/__/____", Format(RS_Land("lnd_radate"), "mm/dd/yyyy"))
    dc_ab.Text = IIf(IsNull(RS_Land("lnd_ab")), "", RS_Land("lnd_ab"))
    txt_abdate.Text = IIf(IsNull(RS_Land("lnd_abdate")), "__/__/____", Format(RS_Land("lnd_abdate"), "mm/dd/yyyy"))
    txt_memo.Text = IIf(IsNull(RS_Land("lnd_memo")), "", RS_Land("lnd_memo"))
    txt_eradate.Text = IIf(IsNull(RS_Land("lnd_eradate")), "__/__/____", Format(RS_Land("lnd_eradate"), "mm/dd/yyyy"))
    txt_rpname.Text = IIf(IsNull(RS_Land("lnd_rpname")), "", RS_Land("lnd_rpname"))
    txt_spin.Text = IIf(IsNull(RS_Land("lnd_spin")), "", RS_Land("lnd_spin"))
    txt_std.Text = IIf(IsNull(RS_Land("lnd_std")), "", RS_Land("lnd_std"))
    txt_spav.Text = IIf(IsNull(RS_Land("lnd_spav")), "", RS_Land("lnd_spav"))
    txt_spowner.Text = IIf(IsNull(RS_Land("lnd_spowner")), "", RS_Land("lnd_spowner"))
    txt_sqtr.Text = IIf(IsNull(RS_Land("lnd_sqtr")), "", RS_Land("lnd_sqtr"))
    txt_syear.Text = IIf(IsNull(RS_Land("lnd_syear")), "", RS_Land("lnd_syear"))
    txt_sparea.Text = IIf(IsNull(RS_Land("lnd_sparea")), "", RS_Land("lnd_sparea"))
    txt_rp.Text = IIf(IsNull(RS_Land("lnd_rp")), "", RS_Land("lnd_rp"))
    txt_rpdate.Text = IIf(IsNull(RS_Land("lnd_rpdate")), "__/__/____", Format(RS_Land("lnd_rpdate"), "mm/dd/yyyy"))
    
    i = 1
    'get land appraisal details
    Set RS_Details = New ADODB.Recordset
    RS_Details.Open "SELECT *" & _
        " From tbllandladtl" & _
        " WHERE (((tbllandladtl.la_lnkctrlno)=" & lCtrlno & "))", oCon_Svr, adOpenStatic, adLockReadOnly

    Do While Not RS_Details.EOF
        pa_LA(i, 1) = RS_Details("la_class")
        pa_LA(i, 2) = RS_Details("la_sclass")
        pa_LA(i, 3) = RS_Details("la_area")
        pa_LA(i, 4) = RS_Details("la_uvalue")
        pa_LA(i, 5) = RS_Details("la_bmarketvalue")
        pa_LA(i, 6) = RS_Details("la_afactors")
        pa_LA(i, 7) = RS_Details("la_padj")
        pa_LA(i, 8) = RS_Details("la_vadj")
        pa_LA(i, 9) = RS_Details("la_mvalue")
        pa_LA(i, 10) = RS_Details("la_actualuse")
        pa_LA(i, 11) = RS_Details("la_alevel")
        pa_LA(i, 12) = RS_Details("la_avalue")
        pa_LA(i, 13) = IIf(IsNull(RS_Details("la_corner")), "", RS_Details("la_corner"))
    
        i = i + 1
        RS_Details.MoveNext
    Loop

    Set RS_Details = Nothing

    i = 1
    'get other improvements details
    Set RS_Details = New ADODB.Recordset
    RS_Details.Open "SELECT *" & _
        " From tbllandoidtl" & _
        " WHERE (((tbllandoidtl.oi_lnkctrlno)=" & lCtrlno & "))", oCon_Svr, adOpenStatic, adLockReadOnly

    Do While Not RS_Details.EOF
        pa_OI(i, 1) = RS_Details("oi_kind")
        pa_OI(i, 2) = RS_Details("oi_total")
        pa_OI(i, 3) = RS_Details("oi_uvalue")
        pa_OI(i, 4) = RS_Details("oi_bmarketvalue")
        pa_OI(i, 5) = RS_Details("oi_afactors")
        pa_OI(i, 6) = RS_Details("oi_padj")
        pa_OI(i, 7) = RS_Details("oi_vadj")
        pa_OI(i, 8) = RS_Details("oi_mvalue")
        pa_OI(i, 9) = RS_Details("oi_alevel")
        pa_OI(i, 10) = RS_Details("oi_avalue")
    
        i = i + 1
        RS_Details.MoveNext
    Loop

    Set RS_Details = Nothing
End If

Set RS_Land = Nothing

End Sub

Private Sub Get_Location()

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(txt_pin.Text, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(txt_pin.Text, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & Mid$(txt_pin.Text, 8, 4) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    txt_proploc.Text = RS_Loc("brgy_desc") & " " & RS_Loc("mun_desc") & " " & RS_Loc("prov_desc")
Else
    MsgBox "Invalid Pin!", vbCritical + vbOKOnly, "Warning!"
    txt_pin.SetFocus
End If

End Sub

Private Sub Get_LocationOLD()

Dim RS_Loc As ADODB.Recordset

Set RS_Loc = New ADODB.Recordset
RS_Loc.Open "SELECT tblbarangay.brgy_desc, tblmunicipality.mun_desc, tblprovince.prov_desc" & _
    " FROM (tblprovince INNER JOIN tblmunicipality ON tblprovince.prov_ctrlno = tblmunicipality.mun_lnkctrno) INNER JOIN tblbarangay ON tblmunicipality.mun_ctrlno = tblbarangay.brgy_lnkctrlno" & _
    " WHERE (((tblprovince.prov_code)='" & Left$(txt_opin.Text, 3) & "') AND ((tblmunicipality.mun_code)='" & Mid$(txt_opin.Text, 5, 2) & "') AND ((tblbarangay.brgy_code)='" & "0" & Mid$(txt_opin.Text, 8, 3) & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Loc.EOF Then
    txt_proploc.Text = RS_Loc("brgy_desc") & " " & RS_Loc("mun_desc") & " " & RS_Loc("prov_desc")
Else
    MsgBox "Invalid Pin!", vbCritical + vbOKOnly, "Warning!"
    txt_opin.SetFocus
End If

End Sub

Private Sub txt_pin_LostFocus()
    'If txt_arp.Text <> "" Then
    '    Call txt_arp_LostFocus
    'End If
End Sub

Private Sub txt_radate_GotFocus()
txt_radate.SelStart = 0
txt_radate.SelLength = Len(txt_radate.Text)
End Sub

Private Sub txt_radate_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_rp_Change()
    txt_rp.Text = StrConv(txt_rp.Text, vbUpperCase)
End Sub

Private Sub txt_rpdate_GotFocus()
txt_rpdate.SelStart = 0
txt_rpdate.SelLength = Len(txt_rpdate.Text)
End Sub

Private Sub txt_rpdate_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_rpname_Change()
    txt_rpname.Text = StrConv(txt_rpname.Text, vbProperCase)
End Sub

Private Sub txt_south_Change()
    'txt_south.Text = StrConv(txt_south.Text, vbUpperCase)
    If Len(txt_south.Text) > 70 Then
        txt_south.Text = Left$(txt_south.Text, 70)
    End If
End Sub

Private Sub txt_spin_GotFocus()

If lbl_status.Caption = "New" Then
    txt_spin.Text = txt_pin.Text
    txt_spowner.Text = cmb_owners
End If

End Sub

Private Sub txt_spowner_Change()
    txt_spowner.Text = StrConv(txt_spowner.Text, vbProperCase)
End Sub

Private Sub txt_tcode_Change()

txt_tcode.Text = UCase(txt_tcode.Text)

End Sub

Private Sub txt_vs_Change()
    txt_vs.Text = StrConv(txt_vs.Text, vbUpperCase)
End Sub

Private Sub txt_west_Change()
    'txt_west.Text = StrConv(txt_west.Text, vbUpperCase)
    If Len(txt_west.Text) > 70 Then
        txt_west.Text = Left$(txt_west.Text, 70)
    End If
End Sub
