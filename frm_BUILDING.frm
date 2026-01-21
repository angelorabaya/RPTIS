VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frm_BUILDING 
   Caption         =   "Building Module"
   ClientHeight    =   10560
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14160
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   10560
   ScaleWidth      =   14160
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_taxdectc 
      Caption         =   "Print TD (TC)"
      Enabled         =   0   'False
      Height          =   360
      Left            =   8280
      TabIndex        =   65
      Top             =   10140
      Width           =   1575
   End
   Begin VB.CommandButton cmd_taxdec 
      Caption         =   "Print TD"
      Enabled         =   0   'False
      Height          =   360
      Left            =   6915
      TabIndex        =   64
      Top             =   10140
      Width           =   1380
   End
   Begin VB.CommandButton cmd_lkp 
      Caption         =   "@"
      Height          =   705
      Left            =   3570
      TabIndex        =   143
      TabStop         =   0   'False
      Top             =   435
      Width           =   390
   End
   Begin VB.ComboBox cmb_status 
      Height          =   315
      ItemData        =   "frm_BUILDING.frx":0000
      Left            =   1575
      List            =   "frm_BUILDING.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   75
      Width           =   2385
   End
   Begin VB.ComboBox cmb_stype 
      Height          =   315
      Left            =   11340
      TabIndex        =   34
      Top             =   7080
      Width           =   1320
   End
   Begin VB.CommandButton cmd_dcaitems 
      Caption         =   "Delete"
      Height          =   225
      Left            =   6330
      TabIndex        =   140
      Top             =   5355
      Width           =   645
   End
   Begin VB.CommandButton cmd_dPAppraisal 
      Caption         =   "Delete"
      Height          =   225
      Left            =   6345
      TabIndex        =   139
      Top             =   4245
      Width           =   645
   End
   Begin VB.CommandButton cmd_daitems 
      Caption         =   "Delete"
      Height          =   225
      Left            =   6345
      TabIndex        =   138
      Top             =   3465
      Width           =   645
   End
   Begin VB.CommandButton cmd_DSMaterials 
      Caption         =   "Delete"
      Height          =   225
      Left            =   12660
      TabIndex        =   137
      Top             =   6045
      Width           =   645
   End
   Begin VB.CommandButton cmd_deldim 
      Caption         =   "Delete"
      Height          =   225
      Left            =   12660
      TabIndex        =   136
      Top             =   4995
      Width           =   645
   End
   Begin VB.ComboBox cmb_class 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   13575
      Style           =   1  'Simple Combo
      TabIndex        =   17
      Top             =   4530
      Visible         =   0   'False
      Width           =   390
   End
   Begin VB.CommandButton cmd_adddim 
      Caption         =   "Add"
      Height          =   225
      Left            =   13305
      TabIndex        =   32
      Top             =   4995
      Width           =   645
   End
   Begin VB.CommandButton cmd_save 
      Appearance      =   0  'Flat
      Caption         =   "&Save"
      Enabled         =   0   'False
      Height          =   360
      Left            =   12585
      TabIndex        =   61
      Top             =   10140
      Width           =   1380
   End
   Begin VB.CommandButton cmd_update 
      Appearance      =   0  'Flat
      Caption         =   "&Update"
      Enabled         =   0   'False
      Height          =   360
      Left            =   11205
      TabIndex        =   62
      Top             =   10140
      Width           =   1380
   End
   Begin VB.CommandButton cmd_delete 
      Appearance      =   0  'Flat
      Caption         =   "&Delete"
      Enabled         =   0   'False
      Height          =   360
      Left            =   9840
      TabIndex        =   63
      Top             =   10140
      Width           =   1380
   End
   Begin VB.CommandButton cmd_SMaterials 
      Caption         =   "Add"
      Height          =   225
      Left            =   13305
      TabIndex        =   33
      Top             =   6045
      Width           =   645
   End
   Begin VB.CommandButton cmd_caitems 
      Caption         =   "Add"
      Height          =   225
      Left            =   6975
      TabIndex        =   38
      Top             =   5355
      Width           =   645
   End
   Begin VB.CommandButton cmd_PAppraisal 
      Caption         =   "Add"
      Height          =   225
      Left            =   6990
      TabIndex        =   37
      Top             =   4245
      Width           =   645
   End
   Begin VB.ComboBox dc_ab 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9660
      TabIndex        =   47
      Top             =   8580
      Width           =   2505
   End
   Begin VB.ComboBox dc_ra 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9660
      TabIndex        =   45
      Top             =   8190
      Width           =   2505
   End
   Begin VB.ComboBox dc_aa 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9660
      TabIndex        =   43
      Top             =   7815
      Width           =   2505
   End
   Begin VB.CommandButton cmd_aitems 
      Caption         =   "Add"
      Height          =   225
      Left            =   6990
      TabIndex        =   36
      Top             =   3465
      Width           =   645
   End
   Begin VB.ComboBox cmb_actualuse 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9030
      Style           =   1  'Simple Combo
      TabIndex        =   23
      Top             =   2310
      Width           =   4935
   End
   Begin MSMask.MaskEdBox txt_pin 
      Height          =   330
      Left            =   690
      TabIndex        =   1
      Top             =   435
      Width           =   2430
      _ExtentX        =   4286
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
   Begin MSMask.MaskEdBox txt_cc 
      Height          =   330
      Left            =   9030
      TabIndex        =   28
      Top             =   4185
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
   Begin MSMask.MaskEdBox txt_dc 
      Height          =   330
      Left            =   11550
      TabIndex        =   30
      Top             =   4185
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
   Begin MSMask.MaskEdBox txt_co 
      Height          =   330
      Left            =   9030
      TabIndex        =   29
      Top             =   4575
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
   Begin MSMask.MaskEdBox txt_do 
      Height          =   330
      Left            =   11550
      TabIndex        =   31
      Top             =   4560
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_Dimension 
      Height          =   795
      Left            =   7785
      TabIndex        =   94
      Top             =   5220
      Width           =   6165
      _ExtentX        =   10874
      _ExtentY        =   1402
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_AItems 
      Height          =   525
      Left            =   225
      TabIndex        =   95
      Top             =   3690
      Width           =   7410
      _ExtentX        =   13070
      _ExtentY        =   926
      _Version        =   393216
      BackColor       =   16777215
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_PAppraisal 
      Height          =   825
      Left            =   225
      TabIndex        =   97
      Top             =   4470
      Width           =   7410
      _ExtentX        =   13070
      _ExtentY        =   1455
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_CAItems 
      Height          =   780
      Left            =   225
      TabIndex        =   99
      Top             =   5580
      Width           =   7410
      _ExtentX        =   13070
      _ExtentY        =   1376
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_SMaterials 
      Height          =   780
      Left            =   7785
      TabIndex        =   101
      Top             =   6255
      Width           =   6165
      _ExtentX        =   10874
      _ExtentY        =   1376
      _Version        =   393216
      BackColorBkg    =   14737632
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid fg_PAssessment 
      Height          =   945
      Left            =   225
      TabIndex        =   103
      Top             =   6630
      Width           =   7410
      _ExtentX        =   13070
      _ExtentY        =   1667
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
      Left            =   12720
      TabIndex        =   44
      Top             =   7785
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
      Left            =   12720
      TabIndex        =   46
      Top             =   8175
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
      Left            =   12720
      TabIndex        =   48
      Top             =   8565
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
   Begin MSMask.MaskEdBox txt_eradate 
      Height          =   330
      Left            =   3375
      TabIndex        =   50
      Top             =   8580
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
      Left            =   5205
      TabIndex        =   60
      Top             =   10125
      Width           =   1230
      _ExtentX        =   2170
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
   Begin MSMask.MaskEdBox txt_opin 
      Height          =   330
      Left            =   690
      TabIndex        =   3
      Top             =   810
      Width           =   2850
      _ExtentX        =   5027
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
   Begin VB.Label Label65 
      AutoSize        =   -1  'True
      Caption         =   "OPIN"
      Height          =   195
      Left            =   255
      TabIndex        =   144
      Top             =   870
      Width           =   390
   End
   Begin MSForms.TextBox txt_vs 
      Height          =   330
      Left            =   3135
      TabIndex        =   2
      Top             =   435
      Width           =   405
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "714;582"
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
      Left            =   5205
      TabIndex        =   6
      Top             =   90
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
      TabIndex        =   142
      Top             =   1215
      Width           =   1485
   End
   Begin VB.Label Label64 
      AutoSize        =   -1  'True
      Caption         =   "Status"
      Height          =   195
      Left            =   255
      TabIndex        =   141
      Top             =   120
      Width           =   450
   End
   Begin VB.Label Label63 
      AutoSize        =   -1  'True
      Caption         =   "Classification"
      Height          =   195
      Left            =   12990
      TabIndex        =   135
      Top             =   4275
      Visible         =   0   'False
      Width           =   915
   End
   Begin MSForms.TextBox txt_BUCC 
      Height          =   300
      Left            =   10755
      TabIndex        =   35
      Top             =   9675
      Visible         =   0   'False
      Width           =   1695
      VariousPropertyBits=   751847449
      BorderStyle     =   1
      Size            =   "2990;529"
      SpecialEffect   =   0
      FontEffects     =   1073750016
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   2
   End
   Begin VB.Label Label62 
      AutoSize        =   -1  'True
      Caption         =   "BUCC"
      Enabled         =   0   'False
      Height          =   195
      Left            =   10230
      TabIndex        =   134
      Top             =   9720
      Visible         =   0   'False
      Width           =   435
   End
   Begin VB.Label Label61 
      AutoSize        =   -1  'True
      Caption         =   "S-Type"
      Height          =   195
      Left            =   10740
      TabIndex        =   133
      Top             =   7125
      Width           =   510
   End
   Begin VB.Label Label60 
      AutoSize        =   -1  'True
      Caption         =   "Total Floor Area / Volume"
      Height          =   195
      Left            =   7785
      TabIndex        =   132
      Top             =   7110
      Width           =   1815
   End
   Begin MSForms.TextBox txt_totfarea 
      Height          =   300
      Left            =   9675
      TabIndex        =   131
      TabStop         =   0   'False
      Top             =   7080
      Width           =   930
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "1640;529"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label59 
      BackColor       =   &H00800000&
      Caption         =   "Dimension (Floor Area)"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   7785
      TabIndex        =   130
      Top             =   4995
      Width           =   6165
   End
   Begin VB.Label Label58 
      AutoSize        =   -1  'True
      Caption         =   "Recording Personnel"
      Height          =   195
      Left            =   255
      TabIndex        =   129
      Top             =   10185
      Width           =   1485
   End
   Begin MSForms.TextBox txt_rp 
      Height          =   300
      Left            =   1800
      TabIndex        =   59
      Top             =   10125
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
      Left            =   4800
      TabIndex        =   128
      Top             =   10185
      Width           =   345
   End
   Begin MSForms.TextBox txt_spin 
      Height          =   300
      Left            =   840
      TabIndex        =   52
      Top             =   9300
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
      Left            =   255
      Top             =   9210
      Width           =   13710
   End
   Begin VB.Label Label56 
      BackColor       =   &H00800000&
      Caption         =   "Record of Superseded Assessmet"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   255
      TabIndex        =   127
      Top             =   8985
      Width           =   13710
   End
   Begin VB.Label Label55 
      AutoSize        =   -1  'True
      Caption         =   "PIN"
      Height          =   195
      Left            =   450
      TabIndex        =   126
      Top             =   9360
      Width           =   270
   End
   Begin VB.Label Label54 
      AutoSize        =   -1  'True
      Caption         =   "TD #"
      Height          =   195
      Left            =   3330
      TabIndex        =   125
      Top             =   9360
      Width           =   375
   End
   Begin MSForms.TextBox txt_std 
      Height          =   300
      Left            =   3825
      TabIndex        =   53
      Top             =   9300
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
      Left            =   7860
      TabIndex        =   54
      Top             =   9315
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
      Left            =   5940
      TabIndex        =   124
      Top             =   9360
      Width           =   1785
   End
   Begin MSForms.TextBox txt_spowner 
      Height          =   300
      Left            =   10740
      TabIndex        =   55
      Top             =   9330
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
      Left            =   9540
      TabIndex        =   123
      Top             =   9375
      Width           =   1200
   End
   Begin VB.Label Label51 
      AutoSize        =   -1  'True
      Caption         =   "Effictivity of Assessment"
      Height          =   195
      Left            =   450
      TabIndex        =   122
      Top             =   9705
      Width           =   1695
   End
   Begin MSForms.TextBox txt_sqtr 
      Height          =   300
      Left            =   2745
      TabIndex        =   56
      Top             =   9645
      Width           =   390
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "688;529"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_sparea 
      Height          =   300
      Left            =   7860
      TabIndex        =   58
      Top             =   9660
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
      Left            =   5955
      TabIndex        =   121
      Top             =   9705
      Width           =   1545
   End
   Begin MSForms.TextBox txt_syear 
      Height          =   300
      Left            =   3825
      TabIndex        =   57
      Top             =   9660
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
      TabIndex        =   120
      Top             =   9705
      Width           =   255
   End
   Begin VB.Label Label48 
      AutoSize        =   -1  'True
      Caption         =   "Year"
      Height          =   195
      Left            =   3330
      TabIndex        =   119
      Top             =   9705
      Width           =   330
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "TD"
      Height          =   195
      Left            =   255
      TabIndex        =   118
      Top             =   1275
      Width           =   225
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "PIN"
      Height          =   195
      Left            =   255
      TabIndex        =   117
      Top             =   510
      Width           =   270
   End
   Begin VB.Label Label47 
      AutoSize        =   -1  'True
      Caption         =   "Date of Entry in the Record of Assessment"
      Height          =   195
      Left            =   255
      TabIndex        =   116
      Top             =   8625
      Width           =   3000
   End
   Begin MSForms.TextBox txt_rpname 
      Height          =   330
      Left            =   4950
      TabIndex        =   51
      Top             =   8580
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
      Left            =   4665
      TabIndex        =   115
      Top             =   8640
      Width           =   180
   End
   Begin VB.Label Label45 
      AutoSize        =   -1  'True
      Caption         =   "Memoranda (Press F1 for lookup)"
      Height          =   195
      Left            =   210
      TabIndex        =   114
      Top             =   7590
      Width           =   2340
   End
   Begin MSForms.TextBox txt_memo 
      Height          =   720
      Left            =   240
      TabIndex        =   49
      Top             =   7815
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
      Left            =   12285
      TabIndex        =   113
      Top             =   8610
      Width           =   345
   End
   Begin VB.Label Label43 
      AutoSize        =   -1  'True
      Caption         =   "Approved by"
      Height          =   195
      Left            =   7785
      TabIndex        =   112
      Top             =   8655
      Width           =   900
   End
   Begin VB.Label Label42 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   315
      Left            =   12285
      TabIndex        =   111
      Top             =   8205
      Width           =   345
   End
   Begin VB.Label Label41 
      AutoSize        =   -1  'True
      Caption         =   "Recommending Approval"
      Height          =   195
      Left            =   7785
      TabIndex        =   110
      Top             =   8280
      Width           =   1785
   End
   Begin VB.Label Label39 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      Height          =   315
      Left            =   12285
      TabIndex        =   109
      Top             =   7830
      Width           =   345
   End
   Begin VB.Label Label38 
      AutoSize        =   -1  'True
      Caption         =   "Appraised/Assessed by"
      Height          =   195
      Left            =   7785
      TabIndex        =   108
      Top             =   7890
      Width           =   1665
   End
   Begin VB.Label Label37 
      AutoSize        =   -1  'True
      Caption         =   "Effectivity of Assmt. / Reassessment:"
      Height          =   195
      Left            =   9660
      TabIndex        =   107
      Top             =   7470
      Width           =   2625
   End
   Begin MSForms.OptionButton ob_tax 
      Height          =   330
      Left            =   7785
      TabIndex        =   39
      Top             =   7395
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
      Left            =   8745
      TabIndex        =   40
      Top             =   7410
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
      Left            =   12720
      TabIndex        =   41
      Top             =   7410
      Width           =   300
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "529;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label36 
      AutoSize        =   -1  'True
      Caption         =   "Qtr."
      Height          =   195
      Left            =   12390
      TabIndex        =   106
      Top             =   7470
      Width           =   255
   End
   Begin MSForms.TextBox txt_yr 
      Height          =   330
      Left            =   13320
      TabIndex        =   42
      Top             =   7410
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
      Caption         =   "Yr."
      Height          =   195
      Left            =   13095
      TabIndex        =   105
      Top             =   7470
      Width           =   195
   End
   Begin VB.Label Label34 
      BackColor       =   &H00800000&
      Caption         =   "Property Assessment"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   225
      TabIndex        =   104
      Top             =   6405
      Width           =   7410
   End
   Begin VB.Label Label22 
      BackColor       =   &H00800000&
      Caption         =   "Structural Materials"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   7785
      TabIndex        =   102
      Top             =   6045
      Width           =   6165
   End
   Begin VB.Label Label21 
      BackColor       =   &H00800000&
      Caption         =   "Cost of Additional Items"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   225
      TabIndex        =   100
      Top             =   5355
      Width           =   7410
   End
   Begin VB.Label Label20 
      BackColor       =   &H00800000&
      Caption         =   "Property Appraisal"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   225
      TabIndex        =   98
      Top             =   4245
      Width           =   7410
   End
   Begin VB.Label Label19 
      BackColor       =   &H00800000&
      Caption         =   "Additional Items"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   225
      TabIndex        =   96
      Top             =   3465
      Width           =   7410
   End
   Begin MSForms.TextBox txt_larea 
      Height          =   330
      Left            =   6930
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   3045
      Width           =   675
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "1191;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      Caption         =   "Area"
      Height          =   195
      Left            =   6525
      TabIndex        =   93
      Top             =   3120
      Width           =   330
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      Caption         =   "TD"
      Height          =   195
      Left            =   4440
      TabIndex        =   92
      Top             =   3120
      Width           =   225
   End
   Begin MSForms.TextBox txt_ltd 
      Height          =   330
      Left            =   4725
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   3060
      Width           =   1680
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "2963;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_llot 
      Height          =   330
      Left            =   3030
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   3045
      Width           =   1305
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "2302;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Lot #"
      Height          =   195
      Left            =   2460
      TabIndex        =   91
      Top             =   3135
      Width           =   375
   End
   Begin MSForms.TextBox txt_loct 
      Height          =   330
      Left            =   975
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   3075
      Width           =   1335
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "2355;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "OCT/TC"
      Height          =   195
      Left            =   240
      TabIndex        =   90
      Top             =   3135
      Width           =   615
   End
   Begin MSForms.TextBox txt_lowner 
      Height          =   330
      Left            =   975
      TabIndex        =   16
      Top             =   2655
      Width           =   6630
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "11695;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Owner"
      Height          =   195
      Left            =   225
      TabIndex        =   89
      Top             =   2715
      Width           =   465
   End
   Begin VB.Label Label5 
      BackColor       =   &H00800000&
      Caption         =   "Land Reference"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   225
      TabIndex        =   88
      Top             =   2355
      Width           =   7410
   End
   Begin MSForms.TextBox txt_nstorey 
      Height          =   330
      Left            =   9030
      TabIndex        =   27
      Top             =   3810
      Width           =   4920
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "8678;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_bage 
      Height          =   330
      Left            =   9030
      TabIndex        =   26
      Top             =   3435
      Width           =   4920
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "8678;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label33 
      AutoSize        =   -1  'True
      Caption         =   "No. of Storeys"
      Height          =   195
      Left            =   7785
      TabIndex        =   87
      Top             =   3870
      Width           =   1005
   End
   Begin VB.Label Label32 
      AutoSize        =   -1  'True
      Caption         =   "Bldg. Age"
      Height          =   195
      Left            =   7785
      TabIndex        =   86
      Top             =   3480
      Width           =   690
   End
   Begin VB.Label Label31 
      AutoSize        =   -1  'True
      Caption         =   "Date Occupied"
      Height          =   195
      Left            =   10335
      TabIndex        =   85
      Top             =   4635
      Width           =   1080
   End
   Begin VB.Label Label30 
      AutoSize        =   -1  'True
      Caption         =   "Date Completed"
      Height          =   195
      Left            =   10320
      TabIndex        =   84
      Top             =   4245
      Width           =   1140
   End
   Begin VB.Label Label29 
      AutoSize        =   -1  'True
      Caption         =   "C-Occupancy"
      Height          =   195
      Left            =   7785
      TabIndex        =   83
      Top             =   4665
      Width           =   990
   End
   Begin VB.Label Label28 
      AutoSize        =   -1  'True
      Caption         =   "C-Completion"
      Height          =   195
      Left            =   7785
      TabIndex        =   82
      Top             =   4245
      Width           =   930
   End
   Begin VB.Label Label27 
      AutoSize        =   -1  'True
      Caption         =   "CCT"
      Height          =   195
      Left            =   7785
      TabIndex        =   81
      Top             =   3090
      Width           =   315
   End
   Begin VB.Label Label26 
      AutoSize        =   -1  'True
      Caption         =   "Bldg. Permit No."
      Height          =   195
      Left            =   7785
      TabIndex        =   80
      Top             =   2730
      Width           =   1140
   End
   Begin VB.Label Label25 
      AutoSize        =   -1  'True
      Caption         =   "Actual Use"
      Height          =   195
      Left            =   7785
      TabIndex        =   79
      Top             =   2370
      Width           =   780
   End
   Begin MSForms.TextBox txt_cct 
      Height          =   330
      Left            =   9030
      TabIndex        =   25
      Top             =   3060
      Width           =   4935
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "8705;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_bpermit 
      Height          =   330
      Left            =   9030
      TabIndex        =   24
      Top             =   2685
      Width           =   4935
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "8705;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_lbldg 
      Height          =   330
      Left            =   9030
      TabIndex        =   22
      Top             =   1935
      Width           =   4935
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "8705;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      Caption         =   "Kind of Bldg."
      Height          =   195
      Left            =   7785
      TabIndex        =   78
      Top             =   1995
      Width           =   900
   End
   Begin VB.Label Label23 
      BackColor       =   &H00800000&
      Caption         =   "General Description"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   7740
      TabIndex        =   77
      Top             =   1635
      Width           =   6225
   End
   Begin MSForms.TextBox txt_proploc 
      Height          =   330
      Left            =   2880
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   1920
      Width           =   4755
      VariousPropertyBits=   751847455
      BorderStyle     =   1
      Size            =   "8387;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_plstreet 
      Height          =   330
      Left            =   1245
      TabIndex        =   14
      Top             =   1920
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
      TabIndex        =   76
      Top             =   1995
      Width           =   840
   End
   Begin VB.Label Label40 
      BackColor       =   &H00800000&
      Caption         =   "Building Location"
      ForeColor       =   &H0000FFFF&
      Height          =   225
      Left            =   225
      TabIndex        =   75
      Top             =   1635
      Width           =   7410
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Owner's Name"
      Height          =   195
      Left            =   4050
      TabIndex        =   74
      Top             =   135
      Width           =   1035
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Address"
      Height          =   195
      Left            =   4050
      TabIndex        =   73
      Top             =   480
      Width           =   570
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      Caption         =   "Tel. No."
      Height          =   195
      Left            =   4050
      TabIndex        =   72
      Top             =   1230
      Width           =   570
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      Caption         =   "TIN"
      Height          =   195
      Left            =   4050
      TabIndex        =   71
      Top             =   855
      Width           =   270
   End
   Begin MSForms.TextBox txt_address 
      Height          =   330
      Left            =   5205
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   465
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
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   1185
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
      TabIndex        =   70
      Top             =   150
      Width           =   900
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      Caption         =   "Address"
      Height          =   195
      Left            =   9045
      TabIndex        =   69
      Top             =   495
      Width           =   570
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      Caption         =   "TIN"
      Height          =   195
      Left            =   9045
      TabIndex        =   68
      Top             =   870
      Width           =   270
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      Caption         =   "Tel. No."
      Height          =   195
      Left            =   9045
      TabIndex        =   67
      Top             =   1230
      Width           =   570
   End
   Begin MSForms.TextBox txt_admin 
      Height          =   330
      Left            =   10065
      TabIndex        =   10
      Top             =   105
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
      TabIndex        =   13
      Top             =   1185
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
      TabIndex        =   11
      Top             =   465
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
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   825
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
      TabIndex        =   12
      Top             =   825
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
      Left            =   2640
      TabIndex        =   66
      Top             =   1260
      Width           =   525
   End
   Begin MSForms.TextBox txt_tcode 
      Height          =   330
      Left            =   3225
      TabIndex        =   5
      Top             =   1185
      Width           =   735
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "1296;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox txt_arp 
      Height          =   330
      Left            =   690
      TabIndex        =   4
      Top             =   1200
      Width           =   1905
      VariousPropertyBits=   751847451
      BorderStyle     =   1
      Size            =   "3360;582"
      SpecialEffect   =   0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
End
Attribute VB_Name = "frm_BUILDING"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public pBUCC As Variant
Public pStatus As String
Dim lID As Long

Private Sub cmb_actualuse_KeyPress(KeyAscii As Integer)

Dim llngRet As Long
Dim lstrFind As String
Dim objcb As New ComboClass
  
If KeyAscii >= 33 And KeyAscii <= 126 Then
    If cmb_actualuse.SelLength = 0 Then
       lstrFind = cmb_actualuse.Text & Chr(KeyAscii)
    Else
       lstrFind = Left$(cmb_actualuse.Text, cmb_actualuse.SelStart) & Chr(KeyAscii)
    End If
    llngRet = objcb.WinCBFindString(cmb_actualuse.hwnd, lstrFind, False)
    If llngRet <> -1 Then
       cmb_actualuse.ListIndex = llngRet
       cmb_actualuse.SelStart = Len(lstrFind)
       cmb_actualuse.SelLength = Len(cmb_actualuse.Text) - cmb_actualuse.SelStart
       KeyAscii = 0
    Else
        cmb_actualuse = ""
        cmb_actualuse.SelStart = 0
        cmb_actualuse.SelLength = Len(cmb_actualuse.Text) - cmb_actualuse.SelStart
        KeyAscii = 0
    End If
End If

If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub cmb_actualuse_KeyUp(KeyCode As Integer, Shift As Integer)

Dim lclass, lause As String

If KeyCode = 112 Then
    lclass = cmb_class.Text
    lause = cmb_actualuse.Text
    frm_Classification.Show 1, Me
    Call Populate_ActualUse
    If lclass <> "" Then cmb_class.Text = lclass
    If lause <> "" Then cmb_actualuse.Text = lause
End If

End Sub

Private Sub cmb_class_KeyPress(KeyAscii As Integer)

'Dim llngRet As Long
'Dim lstrFind As String
'Dim objcb As New ComboClass
  
'If KeyAscii >= 33 And KeyAscii <= 126 Then
'    If cmb_class.SelLength = 0 Then
'       lstrFind = cmb_class.Text & Chr(KeyAscii)
'    Else
'       lstrFind = Left$(cmb_class.Text, cmb_class.SelStart) & Chr(KeyAscii)
'    End If
'    llngRet = objcb.WinCBFindString(cmb_class.hwnd, lstrFind, False)
'    If llngRet <> -1 Then
'       cmb_class.ListIndex = llngRet
'       cmb_class.SelStart = Len(lstrFind)
'       cmb_class.SelLength = Len(cmb_class.Text) - cmb_class.SelStart
'       KeyAscii = 0
'    Else
'        cmb_class = ""
'        cmb_class.SelStart = 0
'        cmb_class.SelLength = Len(cmb_class.Text) - cmb_class.SelStart
'        KeyAscii = 0
'    End If
'End If

If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub cmb_class_KeyUp(KeyCode As Integer, Shift As Integer)

Dim lclass, lause As String

If KeyCode = 112 Then
    lclass = cmb_class.Text
    lause = cmb_actualuse.Text
    frm_Classification.Show 1, Me
    Call Populate_ActualUse
    If lclass <> "" Then cmb_class.Text = lclass
    If lause <> "" Then cmb_actualuse.Text = lause
End If

End Sub

Private Sub cmb_class_LostFocus()

If fg_PAssessment.TextMatrix(1, 2) <> "" Then
    fg_PAssessment.TextMatrix(1, 1) = cmb_class.Text
End If


End Sub

Private Sub cmb_owners_KeyUp(KeyCode As MSForms.ReturnInteger, Shift As Integer)

If KeyCode = 112 Then
    If cmb_status.Text = "Not Owned" Then
        frm_Owners.pOwner = "B"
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

Private Sub cmb_stype_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmb_stype_KeyUp(KeyCode As Integer, Shift As Integer)

If KeyCode = 112 Then
    frm_SType.Show 1, Me
    Call Populate_Stype
    cmb_stype.SetFocus
End If

End Sub

Private Sub cmd_adddim_Click()
    frm_BUILDDIM.Show 1, Me
End Sub

Public Sub Get_AreaTot()

Dim i As Long
Dim ltot As Currency

For i = 1 To (fg_Dimension.Rows - 1)
    ltot = ltot + Val(fg_Dimension.TextMatrix(i, 2))
Next

txt_totfarea.Text = Round(ltot, 2)

End Sub

Private Sub cmd_adddim_GotFocus()
    cmd_adddim.BackColor = vbYellow
End Sub

Private Sub cmd_adddim_LostFocus()
    cmd_adddim.BackColor = cmd_deldim.BackColor
End Sub

Private Sub cmd_aitems_Click()
    frm_BUILDAITEMS.Show 1, Me
End Sub

Private Sub cmd_aitems_GotFocus()
    cmd_aitems.BackColor = vbYellow
End Sub

Private Sub cmd_aitems_LostFocus()
    cmd_aitems.BackColor = cmd_daitems.BackColor
End Sub

Private Sub cmd_caitems_Click()
    frm_BUILDCAItems.Show 1, Me
End Sub

Public Sub Get_PAssessment()

Dim i, ii, iii As Long
Dim lmvalue, lavalue As Currency
Dim isok As Boolean

Call Populate_PAssessment

For i = 1 To (fg_PAppraisal.Rows - 1)
    lmvalue = lmvalue + Val(fg_PAppraisal.TextMatrix(i, 8))
    'lavalue = lavalue + Val(fg_PAppraisal.TextMatrix(i, 10))
    'lavalue = lavalue + (Val(fg_PAppraisal.TextMatrix(i, 8)) * (Val(fg_PAppraisal.TextMatrix(i, 9)) / 100))
    
    isok = False
    
    For ii = 1 To (fg_PAssessment.Rows - 1)
        If fg_PAssessment.TextMatrix(ii, 1) = fg_PAppraisal.TextMatrix(i, 1) Then
            isok = True
            Exit For
        End If
    Next
    
    If isok = False Then
    
        If fg_PAssessment.TextMatrix(1, 1) <> "" Then
            fg_PAssessment.AddItem ""
            fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 1) = fg_PAppraisal.TextMatrix(i, 1)
            fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 2) = fg_PAppraisal.TextMatrix(i, 2)
            fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 3) = fg_PAppraisal.TextMatrix(i, 8)
            fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 4) = cmb_actualuse.Text
            fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 5) = fg_PAppraisal.TextMatrix(i, 9)
            fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 6) = Nearten(Val(fg_PAppraisal.TextMatrix(i, 8)) * (Val(fg_PAppraisal.TextMatrix(i, 9)) / 100)) 'fg_PAppraisal.TextMatrix(i, 10)
            'lavalue = lavalue + Nearten(Val(fg_PAppraisal.TextMatrix(i, 8)) * (Val(fg_PAppraisal.TextMatrix(i, 9)) / 100))
        Else
            fg_PAssessment.TextMatrix(1, 1) = fg_PAppraisal.TextMatrix(i, 1)
            fg_PAssessment.TextMatrix(1, 2) = fg_PAppraisal.TextMatrix(i, 2)
            fg_PAssessment.TextMatrix(1, 3) = fg_PAppraisal.TextMatrix(i, 8)
            fg_PAssessment.TextMatrix(1, 4) = cmb_actualuse.Text
            fg_PAssessment.TextMatrix(1, 5) = fg_PAppraisal.TextMatrix(i, 9)
            fg_PAssessment.TextMatrix(1, 6) = Nearten(Val(fg_PAppraisal.TextMatrix(i, 8)) * (Val(fg_PAppraisal.TextMatrix(i, 9)) / 100)) 'fg_PAppraisal.TextMatrix(i, 10)
            'lavalue = lavalue + Nearten(Val(fg_PAppraisal.TextMatrix(i, 8)) * (Val(fg_PAppraisal.TextMatrix(i, 9)) / 100))
        End If
    
    Else
        fg_PAssessment.TextMatrix(ii, 1) = fg_PAppraisal.TextMatrix(i, 1)
        fg_PAssessment.TextMatrix(ii, 2) = Val(fg_PAssessment.TextMatrix(ii, 2)) + Val(fg_PAppraisal.TextMatrix(i, 2))
        fg_PAssessment.TextMatrix(ii, 3) = Val(fg_PAssessment.TextMatrix(ii, 3)) + Val(fg_PAppraisal.TextMatrix(i, 8))
        fg_PAssessment.TextMatrix(ii, 4) = cmb_actualuse.Text
        fg_PAssessment.TextMatrix(ii, 5) = fg_PAppraisal.TextMatrix(i, 9)
        fg_PAssessment.TextMatrix(ii, 6) = Val(fg_PAssessment.TextMatrix(ii, 6)) + Nearten(Val(fg_PAppraisal.TextMatrix(i, 8)) * (Val(fg_PAppraisal.TextMatrix(i, 9)) / 100))
        'lavalue = lavalue + Val(fg_PAssessment.TextMatrix(ii, 6)) + Nearten(Val(fg_PAppraisal.TextMatrix(i, 8)) * (Val(fg_PAppraisal.TextMatrix(i, 9)) / 100))
    End If
Next

For i = 1 To (fg_CAItems.Rows - 1)
    lmvalue = lmvalue + Val(fg_CAItems.TextMatrix(i, 9))
    'lavalue = lavalue + (Val(fg_CAItems.TextMatrix(i, 9)) * (Val(fg_CAItems.TextMatrix(i, 10)) / 100))
    'lavalue = lavalue + Nearten(Val(fg_CAItems.TextMatrix(i, 9)) * (Val(fg_CAItems.TextMatrix(i, 10)) / 100))
    
    If fg_PAssessment.TextMatrix(1, 1) <> "" Then
        fg_PAssessment.TextMatrix(1, 2) = Val(fg_PAssessment.TextMatrix(1, 2)) + Val(fg_CAItems.TextMatrix(i, 5))
        fg_PAssessment.TextMatrix(1, 3) = Val(fg_PAssessment.TextMatrix(1, 3)) + Val(fg_CAItems.TextMatrix(i, 9))
        fg_PAssessment.TextMatrix(1, 6) = Val(fg_PAssessment.TextMatrix(1, 6)) + Nearten(Val(fg_CAItems.TextMatrix(i, 9)) * (Val(fg_CAItems.TextMatrix(i, 10)) / 100))
        'lavalue = lavalue + Val(fg_PAssessment.TextMatrix(1, 6)) + Nearten(Val(fg_CAItems.TextMatrix(i, 9)) * (Val(fg_CAItems.TextMatrix(i, 10)) / 100))
    End If
Next

If lmvalue <> 0 Then
    'fg_PAssessment.TextMatrix(1, 1) = cmb_class.Text
    'Select Case (fg_PAppraisal.Rows - 1)
    '    Case 1
    '        fg_PAssessment.TextMatrix(1, 1) = fg_PAppraisal.TextMatrix(1, 1)
    '    Case 2
    '        fg_PAssessment.TextMatrix(1, 1) = fg_PAppraisal.TextMatrix(1, 1) & "/" & fg_PAppraisal.TextMatrix(2, 1)
    '    Case 3
    '        fg_PAssessment.TextMatrix(1, 1) = fg_PAppraisal.TextMatrix(1, 1) & "/" & fg_PAppraisal.TextMatrix(2, 1) & "/" & fg_PAppraisal.TextMatrix(3, 1)
    'End Select
    
    'fg_PAssessment.TextMatrix(1, 2) = txt_totfarea.Text
    'fg_PAssessment.TextMatrix(1, 3) = Format(lmvalue, "###,###,###.00")
    'fg_PAssessment.TextMatrix(1, 4) = cmb_actualuse.Text
    'fg_PAssessment.TextMatrix(1, 5) = IIf(fg_PAppraisal.TextMatrix(1, 9) <> "", fg_PAppraisal.TextMatrix(1, 9), "")
    'fg_PAssessment.TextMatrix(1, 6) = Format(Nearten(lavalue), "###,###,###.00")
    
    lavalue = 0
    For iii = 1 To (fg_PAssessment.Rows - 1)
        lavalue = lavalue + Val(fg_PAssessment.TextMatrix(iii, 6))
    Next
    
    fg_PAssessment.AddItem ""
    fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 6) = Format(Nearten(lavalue), "###,###,###.00")
Else
    fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 1) = ""
    fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 2) = ""
    fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 3) = ""
    fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 4) = ""
    fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 5) = ""
    fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 6) = ""
End If

End Sub

Private Sub cmd_caitems_GotFocus()
    cmd_caitems.BackColor = vbYellow
End Sub

Private Sub cmd_caitems_LostFocus()
    cmd_caitems.BackColor = cmd_dcaitems.BackColor
End Sub

Private Sub cmd_daitems_Click()

'If fg_AItems.Row = 1 And (fg_AItems.Rows - 1) = 1 Then
If fg_AItems.Rows = 2 Then
    fg_AItems.TextMatrix(1, 1) = ""
Else
    fg_AItems.RemoveItem (fg_AItems.Row)
End If

End Sub

Private Sub cmd_dcaitems_Click()

'If fg_CAItems.Row = 1 And (fg_CAItems - 1) = 1 Then
If fg_CAItems.Rows = 2 Then
    fg_CAItems.TextMatrix(1, 1) = ""
    fg_CAItems.TextMatrix(1, 2) = ""
    fg_CAItems.TextMatrix(1, 3) = ""
    fg_CAItems.TextMatrix(1, 4) = ""
    fg_CAItems.TextMatrix(1, 5) = ""
    fg_CAItems.TextMatrix(1, 6) = ""
    fg_CAItems.TextMatrix(1, 7) = ""
    fg_CAItems.TextMatrix(1, 8) = ""
    fg_CAItems.TextMatrix(1, 9) = ""
    fg_CAItems.TextMatrix(1, 10) = ""
    fg_CAItems.TextMatrix(1, 11) = ""
Else
    fg_CAItems.RemoveItem (fg_CAItems.Row)
End If

Call Get_PAssessment

End Sub

Private Sub cmd_deldim_Click()

'If fg_Dimension.Row = 1 And (fg_Dimension.Rows - 1) = 1 Then
If fg_Dimension.Rows = 2 Then
    fg_Dimension.TextMatrix(1, 1) = ""
    fg_Dimension.TextMatrix(1, 2) = ""
Else
    fg_Dimension.RemoveItem (fg_Dimension.Row)
End If

Call Get_AreaTot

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

Dim RS_Del As ADODB.Recordset

'remove dimension
Set RS_Del = New ADODB.Recordset
RS_Del.Open "DELETE FROM tblbuildingfa" & _
    " WHERE (((tblbuildingfa.bf_lnkctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockOptimistic

Set RS_Del = Nothing

'remove structural materials
Set RS_Del = New ADODB.Recordset
RS_Del.Open "DELETE FROM tblbuildingsm" & _
    " WHERE (((tblbuildingsm.bsm_lnkctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockOptimistic

Set RS_Del = Nothing

'remove additional items
Set RS_Del = New ADODB.Recordset
RS_Del.Open "DELETE FROM tblbuildingai" & _
    " WHERE (((tblbuildingai.ba_lnkctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockOptimistic

Set RS_Del = Nothing

'remove property appraisal
Set RS_Del = New ADODB.Recordset
RS_Del.Open "DELETE FROM tblbuildingpa" & _
    " WHERE (((tblbuildingpa.bpa_lnkctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockOptimistic

Set RS_Del = Nothing

'remove cost of additional items
Set RS_Del = New ADODB.Recordset
RS_Del.Open "DELETE FROM tblbuildingcai" & _
    " WHERE (((tblbuildingcai.bai_lnkctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockOptimistic

Set RS_Del = Nothing

'remove tblbuilding
Set RS_Del = New ADODB.Recordset
RS_Del.Open "DELETE FROM tblbuilding" & _
    " WHERE (((tblbuilding.b_ctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockOptimistic

Set RS_Del = Nothing

End Sub

Private Sub cmd_dPAppraisal_Click()

'If fg_PAppraisal.Row = 1 And (fg_PAppraisal.Rows - 1) = 1 Then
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
Else
    fg_PAppraisal.RemoveItem (fg_PAppraisal.Row)
End If

Call Get_PAssessment

End Sub

Private Sub cmd_DSMaterials_Click()

'If fg_SMaterials.Row = 1 And (fg_SMaterials.Rows - 1) = 1 Then
If fg_SMaterials.Rows = 2 Then
    fg_SMaterials.TextMatrix(1, 1) = ""
    fg_SMaterials.TextMatrix(1, 2) = ""
    fg_SMaterials.TextMatrix(1, 3) = ""
Else
    fg_SMaterials.RemoveItem (fg_SMaterials.Row)
End If

End Sub

Private Sub cmd_lkp_Click()

frm_BUILDINGlkp.Show 1, Me

End Sub

Private Sub cmd_PAppraisal_Click()
    'Call txt_BUCC_LostFocus
    frm_BUILDPAppraisal.Show 1, Me
End Sub

Private Sub cmd_PAppraisal_GotFocus()
    cmd_PAppraisal.BackColor = vbYellow
End Sub

Private Sub cmd_PAppraisal_LostFocus()
    cmd_PAppraisal.BackColor = cmd_dPAppraisal.BackColor
End Sub

Private Sub cmd_save_Click()

Dim RS_Bldg As ADODB.Recordset
Dim RS_BldgRef As ADODB.Recordset
Dim RS_Owner As ADODB.Recordset
Dim RS_BFA As ADODB.Recordset
Dim lCtrlno, i As Long
Dim lmv, la, lav As Currency


'On Error GoTo ErrSave

Set RS_BldgRef = New ADODB.Recordset
RS_BldgRef.Open "SELECT tblbuilding.b_arp" & _
    " From tblbuilding" & _
    " WHERE (((tblbuilding.b_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If RS_BldgRef.EOF Then

If txt_arp.Text <> "" And cmb_owners.Text <> "" And txt_proploc.Text <> "" And txt_lowner.Text <> "" And fg_PAssessment.TextMatrix(1, 6) <> "" Then

Set RS_Bldg = New ADODB.Recordset
RS_Bldg.Open "SELECT *" & _
    " From tblbuilding" & _
    " WHERE (((tblbuilding.b_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

RS_Bldg.AddNew
RS_Bldg("b_pin") = txt_pin.Text
RS_Bldg("b_opin") = txt_opin.Text
RS_Bldg("b_vs") = txt_vs.Text
RS_Bldg("b_arp") = txt_arp.Text
RS_Bldg("b_tcode") = txt_tcode.Text

'get owners id
Set RS_Owner = New ADODB.Recordset
RS_Owner.Open "SELECT tblowner.ownr_name, tblowner.ownr_ctrlno" & _
    " From tblowner" & _
    " WHERE (((tblowner.ownr_name)='" & cmb_owners.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Owner.EOF Then
    RS_Bldg("b_ownerid") = RS_Owner("ownr_ctrlno")
End If

Set RS_Owner = Nothing

RS_Bldg("b_admin") = txt_admin.Text
RS_Bldg("b_adminadd") = txt_adminadd.Text
RS_Bldg("b_admintin") = txt_admintin.Text
RS_Bldg("b_admintelno") = txt_admintelno.Text
RS_Bldg("b_class") = cmb_class.Text
RS_Bldg("b_lbldg") = txt_lbldg.Text
RS_Bldg("b_actualuse") = cmb_actualuse.Text
RS_Bldg("b_bpermit") = txt_bpermit.Text
RS_Bldg("b_cct") = txt_cct.Text
RS_Bldg("b_bage") = txt_bage.Text
RS_Bldg("b_nstorey") = txt_nstorey.Text
RS_Bldg("b_cc") = IIf(IsDate(txt_cc.Text), txt_cc.Text, Null)
RS_Bldg("b_dc") = IIf(IsDate(txt_dc.Text), txt_dc.Text, Null)
RS_Bldg("b_co") = IIf(IsDate(txt_co.Text), txt_co.Text, Null)
RS_Bldg("b_do") = IIf(IsDate(txt_do.Text), txt_do.Text, Null)
RS_Bldg("b_totfarea") = txt_totfarea.Text
RS_Bldg("b_stype") = cmb_stype.Text
'RS_BLDG("b_BUCC") = txt_bucc.Text

If ob_tax.Value = True Then
    RS_Bldg("b_tax") = 1
Else
    RS_Bldg("b_tax") = 0
End If

RS_Bldg("b_qtr") = txt_qtr.Text
RS_Bldg("b_yr") = txt_yr.Text
RS_Bldg("b_aa") = dc_aa.Text
RS_Bldg("b_aadate") = IIf(IsDate(txt_aadate.Text), txt_aadate.Text, Null)
RS_Bldg("b_ra") = dc_ra.Text
RS_Bldg("b_radate") = IIf(IsDate(txt_radate.Text), txt_radate.Text, Null)
RS_Bldg("b_ab") = dc_ab.Text
RS_Bldg("b_abdate") = IIf(IsDate(txt_abdate.Text), txt_abdate.Text, Null)
RS_Bldg("b_memo") = txt_memo.Text
RS_Bldg("b_eradate") = IIf(IsDate(txt_eradate.Text), txt_eradate.Text, Null)
RS_Bldg("b_rpname") = txt_rpname.Text
RS_Bldg("b_spin") = txt_spin.Text
RS_Bldg("b_std") = txt_std.Text
RS_Bldg("b_spav") = txt_spav.Text
RS_Bldg("b_spowner") = txt_spowner.Text
RS_Bldg("b_sqtr") = txt_sqtr.Text
RS_Bldg("b_syear") = txt_syear.Text
RS_Bldg("b_sparea") = txt_sparea.Text
RS_Bldg("b_rp") = txt_rp.Text
RS_Bldg("b_rpdate") = IIf(IsDate(txt_rpdate.Text), txt_rpdate.Text, Null)
RS_Bldg("b_user") = pUser
RS_Bldg("b_time") = Now()

'check if cancelled or demolished
If Me.Caption = "Building Module (Cancelled) - Demolished" Then
    RS_Bldg("b_status") = "D"
End If
If Me.Caption = "Building Module (Cancelled)" Then
    RS_Bldg("b_status") = "C"
End If

lmv = 0
la = 0
lav = 0
'update a-value,m-value and area
For i = 1 To fg_PAssessment.Rows - 2
    lmv = lmv + Val(Replace(fg_PAssessment.TextMatrix(i, 3), ",", ""))
    la = la + Val(Replace(fg_PAssessment.TextMatrix(i, 2), ",", ""))
Next

lav = Val(Replace(fg_PAssessment.TextMatrix(fg_PAssessment.Rows - 1, 6), ",", ""))

RS_Bldg("b_avalue") = lav
RS_Bldg("b_mvalue") = lmv
RS_Bldg("b_area") = la

RS_Bldg.Update

Set RS_Bldg = Nothing

'get control number
Set RS_Bldg = New ADODB.Recordset
RS_Bldg.Open "SELECT tblbuilding.b_pin, tblbuilding.b_arp, tblbuilding.b_ctrlno" & _
    " From tblbuilding" & _
    " WHERE (((tblbuilding.b_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Bldg.EOF Then
    lCtrlno = RS_Bldg("b_ctrlno")
End If
Set RS_Bldg = Nothing

'save floor area
Set RS_BFA = New ADODB.Recordset
RS_BFA.Open "SELECT *" & _
    " From tblbuildingfa" & _
    " WHERE (((tblbuildingfa.bf_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic

For i = 1 To (fg_Dimension.Rows - 1)
    If fg_Dimension.TextMatrix(i, 1) <> "" Then
        RS_BFA.AddNew
        RS_BFA("bf_floor") = fg_Dimension.TextMatrix(i, 1)
        RS_BFA("bf_area") = fg_Dimension.TextMatrix(i, 2)
        RS_BFA("bf_unit") = fg_Dimension.TextMatrix(i, 3)
        RS_BFA("bf_lnkctrlno") = lCtrlno
        RS_BFA.Update
    Else
        Exit For
    End If
Next

Set RS_BFA = Nothing

'save SMaterials
Set RS_BFA = New ADODB.Recordset
RS_BFA.Open "SELECT *" & _
    " From tblbuildingsm" & _
    " WHERE (((tblbuildingsm.bsm_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
For i = 1 To (fg_SMaterials.Rows - 1)
    If fg_SMaterials.TextMatrix(i, 1) <> "" Then
        RS_BFA.AddNew
        RS_BFA("bsm_floor") = fg_SMaterials.TextMatrix(i, 1)
        RS_BFA("bsm_spart") = fg_SMaterials.TextMatrix(i, 2)
        RS_BFA("bsm_mused") = fg_SMaterials.TextMatrix(i, 3)
        RS_BFA("bsm_lnkctrlno") = lCtrlno
        RS_BFA.Update
    Else
        Exit For
    End If
Next

Set RS_BFA = Nothing

'save additional items
Set RS_BFA = New ADODB.Recordset
RS_BFA.Open "SELECT *" & _
    " From tblbuildingai" & _
    " WHERE (((tblbuildingai.ba_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
For i = 1 To (fg_AItems.Rows - 1)
    If fg_AItems.TextMatrix(i, 1) <> "" Then
        RS_BFA.AddNew
        RS_BFA("ba_item") = fg_AItems.TextMatrix(i, 1)
        RS_BFA("ba_lnkctrlno") = lCtrlno
        RS_BFA.Update
    Else
        Exit For
    End If
Next

Set RS_BFA = Nothing

'save cost additional items
Set RS_BFA = New ADODB.Recordset
RS_BFA.Open "SELECT *" & _
    " From tblbuildingcai" & _
    " WHERE (((tblbuildingcai.bai_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
For i = 1 To (fg_CAItems.Rows - 1)
    If fg_CAItems.TextMatrix(i, 1) <> "" Then
        RS_BFA.AddNew
        RS_BFA("bai_desc") = fg_CAItems.TextMatrix(i, 1)
        RS_BFA("bai_bucc") = fg_CAItems.TextMatrix(i, 2)
        RS_BFA("bai_brate") = fg_CAItems.TextMatrix(i, 3)
        RS_BFA("bai_buvalue") = fg_CAItems.TextMatrix(i, 4)
        RS_BFA("bai_farea") = fg_CAItems.TextMatrix(i, 5)
        RS_BFA("bai_mvalue") = fg_CAItems.TextMatrix(i, 6)
        RS_BFA("bai_drate") = fg_CAItems.TextMatrix(i, 7)
        RS_BFA("bai_dcost") = fg_CAItems.TextMatrix(i, 8)
        RS_BFA("bai_dmvalue") = fg_CAItems.TextMatrix(i, 9)
        RS_BFA("bai_alevel") = fg_CAItems.TextMatrix(i, 10)
        RS_BFA("bai_avalue") = fg_CAItems.TextMatrix(i, 11)
        RS_BFA("bai_lnkctrlno") = lCtrlno
        RS_BFA.Update
    Else
        Exit For
    End If
Next

Set RS_BFA = Nothing

'save building property assessment
Set RS_BFA = New ADODB.Recordset
RS_BFA.Open "SELECT *" & _
    " From tblbuildingpa" & _
    " WHERE (((tblbuildingpa.bpa_ctrlno)=0))", oCon_Svr, adOpenStatic, adLockOptimistic
    
For i = 1 To (fg_PAppraisal.Rows - 1)
    If fg_PAppraisal.TextMatrix(i, 2) <> "" Then
        RS_BFA.AddNew
        RS_BFA("bpa_desc") = fg_PAppraisal.TextMatrix(i, 1)
        RS_BFA("bpa_farea") = fg_PAppraisal.TextMatrix(i, 2)
        RS_BFA("bpa_bucc") = fg_PAppraisal.TextMatrix(i, 3)
        RS_BFA("bpa_rcom") = fg_PAppraisal.TextMatrix(i, 4)
        RS_BFA("bpa_mvalue") = fg_PAppraisal.TextMatrix(i, 5)
        RS_BFA("bpa_drate") = fg_PAppraisal.TextMatrix(i, 6)
        RS_BFA("bpa_dcost") = fg_PAppraisal.TextMatrix(i, 7)
        RS_BFA("bpa_dmvalue") = fg_PAppraisal.TextMatrix(i, 8)
        RS_BFA("bpa_alevel") = fg_PAppraisal.TextMatrix(i, 9)
        RS_BFA("bpa_avalue") = fg_PAppraisal.TextMatrix(i, 10)
        RS_BFA("bpa_lnkctrlno") = lCtrlno
        RS_BFA.Update
    Else
        Exit For
    End If
Next

Set RS_BFA = Nothing

Call txt_arp_LostFocus

Else
    MsgBox "Invalid Entries!", vbCritical + vbOKOnly, "Warning!"
    'txt_arp.SetFocus
End If

End If
Set RS_BldgRef = Nothing

'Call Clear_Fields
txt_pin.SetFocus

'ErrSave:
'    MsgBox Err.Description, vbCritical + vbOKOnly
    
End Sub

Private Sub cmd_SMaterials_Click()
    frm_BUILDSMATERIALS.Show 1, Me
End Sub

Public Sub Taxdec_Print(pmode As String)

'Dim xlApp As Excel.Application
'Dim xlWB As Excel.Workbook
'Dim oSheet As Object
Dim i As Long
Dim lmv As Currency
Dim RS_Sig As ADODB.Recordset
Dim RS_Tran As ADODB.Recordset
Dim lTTD, lTPIN As String

'Set xlApp = New Excel.Application
'xlApp.Visible = False
'Set xlWB = xlApp.Workbooks.Open(App.Path & "\Reports.xls")

Dim xlApp As Object
Dim xlWB As Object
Dim oSheet As Object

Set xlApp = CreateObject("Excel.Application")
Set xlWB = xlApp.Workbooks.Open(App.Path & "\Reports.xls")

If pStatus = "A" Then
    'Set oSheet = xlWB.Worksheets(4)
    Set oSheet = xlWB.Worksheets("TD")
Else
    If pStatus = "D" Then
        'Set oSheet = xlWB.Worksheets(3)
        Set oSheet = xlWB.Worksheets("TDD")
    Else
        'Set oSheet = xlWB.Worksheets(2)
        Set oSheet = xlWB.Worksheets("TDC")
    End If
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
'    If Right(Me.Caption, 10) = "Demolished" Then
'        Set xlWB = xlApp.Workbooks.Open(App.Path & "\TD4.xls")
'    Else
'        Set xlWB = xlApp.Workbooks.Open(App.Path & "\TD3.xls")
'    End If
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
oSheet.Range("I7").Value = txt_admin.Text
oSheet.Range("I8").Value = txt_adminadd.Text
'oSheet.Range("I4").Value = txt_tin.Text
oSheet.Range("AP6").Value = txt_telno.Text
'oSheet.Range("I6").Value = txt_admintin.Text
oSheet.Range("AP8").Value = txt_admintelno.Text
oSheet.Range("L9").Value = txt_proploc.Text
'oSheet.Range("C10").Value = txt_oct.Text
'oSheet.Range("C11").Value = IIf(txt_date.Text <> "__/__/____", txt_date.Text, "")
'oSheet.Range("I9").Value = txt_survey.Text
'oSheet.Range("I10").Value = txt_lot.Text
'oSheet.Range("I11").Value = txt_blk.Text
'oSheet.Range("C13").Value = txt_north.Text
'oSheet.Range("C14").Value = txt_east.Text
'oSheet.Range("H13").Value = txt_south.Text
'oSheet.Range("H14").Value = txt_west.Text

oSheet.Range("A22").Value = "x"
oSheet.Range("M23").Value = txt_nstorey.Text
oSheet.Range("M24").Value = txt_lbldg.Text

If fg_PAssessment.TextMatrix(1, 6) <> "" Then
    'If (fg_PAssessment.Rows - 1) > 2 Then
    '    For i = 1 To (fg_PAssessment.Rows - 2)
    '        oSheet.Range("A" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 1)
    '        oSheet.Range("C" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 2)
    '        oSheet.Range("D" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 3)
    '        oSheet.Range("F" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 4)
    '        oSheet.Range("H" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 5)
    '        oSheet.Range("J" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 6)
    '        lmv = lmv + Val(Replace(fg_PAssessment.TextMatrix(i, 3), ",", ""))
    '    Next
        
    '    oSheet.Range("J31").Value = fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 6)
    '    oSheet.Range("D31").Value = Format(lmv, "##,###,###.00")
    '    oSheet.Range("D33").Value = English(Val(Replace(fg_PAssessment.TextMatrix((fg_PAssessment.Rows - 1), 6), ",", "")))
    'Else
    
    For i = 1 To (fg_PAssessment.Rows - 2)
        oSheet.Range("A" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 1)
        oSheet.Range("M" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 2)
        oSheet.Range("S" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 3)
        oSheet.Range("AB" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 4)
        oSheet.Range("AK" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 5)
        oSheet.Range("AP" & (28 + (i - 1))).Value = fg_PAssessment.TextMatrix(i, 6)
        lmv = lmv + Val(Replace(fg_PAssessment.TextMatrix(i, 3), ",", ""))
    Next
        
    oSheet.Range("AP31").Value = fg_PAssessment.TextMatrix(fg_PAssessment.Rows - 1, 6)
    oSheet.Range("S31").Value = Format(lmv, "##,###,###.00") 'fg_PAssessment.TextMatrix(1, 3)
    oSheet.Range("L33").Value = English(Val(Replace(fg_PAssessment.TextMatrix(fg_PAssessment.Rows - 1, 6), ",", "")))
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

'populate cancelled box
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
    RS_Tran.Open "SELECT tblbuilding.b_std, tblbuilding.b_pin, tblbuilding.b_arp" & _
        " From tblbuilding" & _
        " WHERE (((tblbuilding.b_std) Like '%" & txt_arp.Text & "%'))", oCon_Svr, adOpenStatic, adLockReadOnly
    
    Do While Not RS_Tran.EOF
        lTTD = lTTD & " / " & RS_Tran("b_arp")
        lTPIN = lTPIN & " / " & RS_Tran("b_pin")
        RS_Tran.MoveNext
    Loop
    
    oSheet.Range("R37").Value = lTTD
    oSheet.Range("R38").Value = lTPIN
End If

Set RS_Tran = Nothing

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
    If pStatus = "D" Then
        xlWB.Worksheets(3).PrintPreview
    Else
        xlWB.Worksheets(2).PrintPreview
    End If
End If

'xlWB.PrintPreview
xlWB.Application.Quit

'Set oSheet = Nothing
Set xlApp = Nothing
Set xlWB = Nothing

End Sub

Private Sub cmd_SMaterials_GotFocus()
    cmd_SMaterials.BackColor = vbYellow
End Sub

Private Sub cmd_SMaterials_LostFocus()
    cmd_SMaterials.BackColor = cmd_DSMaterials.BackColor
End Sub

Private Sub cmd_taxdec_Click()
    Call Taxdec_Print("TN")
    
    'frm_printers.pApp = "B"
    'frm_printers.pPrint = "N"
    'frm_printers.Show 1, Me
End Sub

Private Sub cmd_taxdectc_Click()
    Call Taxdec_Print("TC")
    
    'frm_printers.pApp = "B"
    'frm_printers.pPrint = "TD"
    'frm_printers.Show 1, Me
End Sub

Private Sub cmd_update_Click()

If txt_arp.Text <> "" And cmb_owners.Text <> "" And txt_proploc.Text <> "" And txt_lowner.Text <> "" And fg_PAssessment.TextMatrix(1, 6) <> "" Then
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

End Sub

Private Sub Get_Init()

ob_tax.Value = 1

'Call Populate_Owners
Call Populate_Signatories
Call Populate_ActualUse
Call Populate_Grids
Call Populate_PAssessment
Call Populate_Stype

End Sub

Private Sub Populate_Stype()

Dim RS_SType As ADODB.Recordset

Set RS_SType = New ADODB.Recordset
RS_SType.Open "SELECT tblstype.st_desc" & _
    " From tblstype" & _
    " ORDER BY tblstype.st_desc", oCon_Svr, adOpenStatic, adLockReadOnly

Do While Not RS_SType.EOF

    cmb_stype.AddItem RS_SType("st_desc")

    RS_SType.MoveNext
Loop

Set RS_SType = Nothing

End Sub

Private Sub Populate_Grids()

'dimension grid
fg_Dimension.Rows = 2
fg_Dimension.Cols = 4
fg_Dimension.Clear

fg_Dimension.ColWidth(0) = 200
fg_Dimension.ColWidth(1) = 1500
fg_Dimension.ColWidth(2) = 1500
fg_Dimension.ColWidth(3) = 1000

fg_Dimension.TextMatrix(0, 1) = "Floor"
fg_Dimension.TextMatrix(0, 2) = "Area (sq. m.)"
fg_Dimension.TextMatrix(0, 3) = "Unit"

'structural materials
fg_SMaterials.Rows = 2
fg_SMaterials.Cols = 4
fg_SMaterials.Clear

fg_SMaterials.ColWidth(0) = 200
fg_SMaterials.ColWidth(1) = 1000
fg_SMaterials.ColWidth(2) = 2000
fg_SMaterials.ColWidth(3) = 2000

fg_SMaterials.TextMatrix(0, 1) = "Floor"
fg_SMaterials.TextMatrix(0, 2) = "Structural Part"
fg_SMaterials.TextMatrix(0, 3) = "Material(s) Used"

'Additional Items
fg_AItems.Rows = 2
fg_AItems.Cols = 2
fg_AItems.Clear

fg_AItems.ColWidth(0) = 200
fg_AItems.ColWidth(1) = 3000

fg_AItems.TextMatrix(0, 1) = "Item"

'Property Appraisal
fg_PAppraisal.Rows = 2
fg_PAppraisal.Cols = 11
fg_PAppraisal.Clear

fg_PAppraisal.ColWidth(0) = 200
fg_PAppraisal.ColWidth(1) = 1500
fg_PAppraisal.ColWidth(2) = 1000
fg_PAppraisal.ColWidth(3) = 1500
fg_PAppraisal.ColWidth(4) = 1500
fg_PAppraisal.ColWidth(5) = 1500
fg_PAppraisal.ColWidth(6) = 1500
fg_PAppraisal.ColWidth(7) = 1500
fg_PAppraisal.ColWidth(8) = 1500
fg_PAppraisal.ColWidth(9) = 1500
fg_PAppraisal.ColWidth(10) = 1500

fg_PAppraisal.TextMatrix(0, 1) = "Description"
fg_PAppraisal.TextMatrix(0, 2) = "Floor Area"
fg_PAppraisal.TextMatrix(0, 3) = "BUCC"
fg_PAppraisal.TextMatrix(0, 4) = "% Completion"
fg_PAppraisal.TextMatrix(0, 5) = "Market Value"
fg_PAppraisal.TextMatrix(0, 6) = "D-Rate"
fg_PAppraisal.TextMatrix(0, 7) = "D-Cost"
fg_PAppraisal.TextMatrix(0, 8) = "D-Market Value"
fg_PAppraisal.TextMatrix(0, 9) = "A-Level"
fg_PAppraisal.TextMatrix(0, 10) = "A-Value"

'Cost of Additional Items
fg_CAItems.Rows = 2
fg_CAItems.Cols = 12
fg_CAItems.Clear

fg_CAItems.ColWidth(0) = 200
fg_CAItems.ColWidth(1) = 1500
fg_CAItems.ColWidth(2) = 1500
fg_CAItems.ColWidth(3) = 1500
fg_CAItems.ColWidth(4) = 1500
fg_CAItems.ColWidth(5) = 1500
fg_CAItems.ColWidth(6) = 1500
fg_CAItems.ColWidth(7) = 1500
fg_CAItems.ColWidth(8) = 1500
fg_CAItems.ColWidth(9) = 1500
fg_CAItems.ColWidth(10) = 1500
fg_CAItems.ColWidth(11) = 1500

fg_CAItems.TextMatrix(0, 1) = "Description"
fg_CAItems.TextMatrix(0, 2) = "BUCC"
fg_CAItems.TextMatrix(0, 3) = "B-Rate"
fg_CAItems.TextMatrix(0, 4) = "B-Unit Value"
fg_CAItems.TextMatrix(0, 5) = "Floor Area"
fg_CAItems.TextMatrix(0, 6) = "Market Value"
fg_CAItems.TextMatrix(0, 7) = "D-Rate"
fg_CAItems.TextMatrix(0, 8) = "D-Cost"
fg_CAItems.TextMatrix(0, 9) = "D-MValue"
fg_CAItems.TextMatrix(0, 10) = "A-Level"
fg_CAItems.TextMatrix(0, 11) = "A-Value"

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

Private Sub Populate_ActualUse()

Dim RS_Class As ADODB.Recordset

Set RS_Class = New ADODB.Recordset
RS_Class.Open "SELECT tblclassification.c_desc" & _
    " From tblclassification" & _
    " ORDER BY tblclassification.c_desc", oCon_Svr, adOpenStatic, adLockReadOnly

cmb_actualuse.Clear
cmb_class.Clear
Do While Not RS_Class.EOF
    cmb_actualuse.AddItem RS_Class("c_desc")
    cmb_class.AddItem RS_Class("c_desc")
    RS_Class.MoveNext
Loop

Set RS_Class = Nothing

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

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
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
    txt_arp.Text = StrConv(txt_arp.Text, vbUpperCase)
    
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

Call Get_Info
Call Get_LandDetails(lstat)
'Call Get_Location

End Sub

Private Sub Get_Info()

Dim RS_Bldg As ADODB.Recordset
Dim RS_Owner As ADODB.Recordset
Dim RS_Tran As ADODB.Recordset

'Set RS_BLDG = New ADODB.Recordset
'RS_BLDG.Open "SELECT *" & _
'    " From building" & _
'    " WHERE (((building.b_pin)='" & txt_pin.Text & "') AND ((building.b_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

Set RS_Bldg = New ADODB.Recordset
RS_Bldg.Open "SELECT * FROM tblbuilding" & _
    " WHERE (((tblbuilding.b_arp)='" & txt_arp.Text & "'))", oCon_Svr, adOpenStatic, adLockReadOnly

If Not RS_Bldg.EOF Then
    If InStr(1, RS_Bldg("b_pin"), "(", vbTextCompare) <> 0 Then
        cmb_status.Text = "Not Owned"
        Call cmb_status_Click
        txt_pin.Text = RS_Bldg("b_pin")
    Else
        cmb_status.Text = "Owned"
        Call cmb_status_Click
        txt_pin.Text = RS_Bldg("b_pin")
    End If
    
    lbl_status.Caption = "Existing"
    cmd_save.Enabled = False
    cmd_update.Enabled = True
    cmd_delete.Enabled = True
    cmd_taxdec.Enabled = True
    cmd_taxdectc.Enabled = True
    
    lID = RS_Bldg("b_ctrlno")
    
    'txt_pin.Text = RS_BLDG("b_pin")
    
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
    pStatus = RS_Bldg("b_status")
    
    If RS_Bldg("b_status") = "A" Then
        Me.Caption = "Building Module (Active)"
    Else
        If RS_Bldg("b_status") = "D" Then
            Me.Caption = "Building Module (Cancelled) - Demolished"
        Else
            Me.Caption = "Building Module (Cancelled)"
        End If
        cmd_save.Enabled = False
        'cmd_update.Enabled = False
        cmd_delete.Enabled = False
        'cmd_taxdec.Enabled = False
        'cmd_taxdectc.Enabled = False
    End If
    
    'If cmb_status.Text <> "Owned" Then
        'get owners id
        Set RS_Owner = New ADODB.Recordset
        RS_Owner.Open "SELECT *" & _
            " From tblowner" & _
            " WHERE (((tblowner.ownr_ctrlno)=" & RS_Bldg("b_ownerid") & "))", oCon_Svr, adOpenStatic, adLockReadOnly
    
        If Not RS_Owner.EOF Then
            cmb_owners.Text = RS_Owner("ownr_name")
            txt_address.Text = IIf(IsNull(RS_Owner("ownr_address")), "", RS_Owner("ownr_address"))
            txt_tin.Text = IIf(IsNull(RS_Owner("ownr_tin")), "", RS_Owner("ownr_tin"))
            txt_telno.Text = IIf(IsNull(RS_Owner("ownr_telno")), "", RS_Owner("ownr_telno"))
        End If
    'End If
    
    If IsNull(RS_Bldg("b_vs")) Then
        txt_vs.Text = ""
    Else
        txt_vs.Text = RS_Bldg("b_vs")
    End If
    
    If Not IsNull(RS_Bldg("b_opin")) Then
        txt_opin.Text = RS_Bldg("b_opin")
    End If
    
    txt_tcode.Text = IIf(IsNull(RS_Bldg("b_tcode")), "", RS_Bldg("b_tcode"))
    txt_admin.Text = IIf(IsNull(RS_Bldg("b_admin")), "", RS_Bldg("b_admin"))
    txt_adminadd.Text = IIf(IsNull(RS_Bldg("b_adminadd")), "", RS_Bldg("b_adminadd"))
    txt_admintin.Text = IIf(IsNull(RS_Bldg("b_admintin")), "", RS_Bldg("b_admintin"))
    txt_admintelno.Text = IIf(IsNull(RS_Bldg("b_admintelno")), "", RS_Bldg("b_admintelno"))
    cmb_class.Text = IIf(IsNull(RS_Bldg("b_class")), "", RS_Bldg("b_class"))
    txt_lbldg.Text = IIf(IsNull(RS_Bldg("b_lbldg")), "", RS_Bldg("b_lbldg"))
    cmb_actualuse.Text = IIf(IsNull(RS_Bldg("b_actualuse")), "", RS_Bldg("b_actualuse"))
    txt_bpermit.Text = IIf(IsNull(RS_Bldg("b_bpermit")), "", RS_Bldg("b_bpermit"))
    txt_cct.Text = IIf(IsNull(RS_Bldg("b_cct")), "", RS_Bldg("b_cct"))
    txt_bage.Text = IIf(IsNull(RS_Bldg("b_bage")), "", RS_Bldg("b_bage"))
    txt_nstorey.Text = IIf(IsNull(RS_Bldg("b_nstorey")), "", RS_Bldg("b_nstorey"))
    txt_cc.Text = IIf(IsNull(RS_Bldg("b_cc")), "__/__/____", Format(RS_Bldg("b_cc"), "mm/dd/yyyy"))
    txt_dc.Text = IIf(IsNull(RS_Bldg("b_dc")), "__/__/____", Format(RS_Bldg("b_dc"), "mm/dd/yyyy"))
    txt_co.Text = IIf(IsNull(RS_Bldg("b_co")), "__/__/____", Format(RS_Bldg("b_co"), "mm/dd/yyyy"))
    txt_do.Text = IIf(IsNull(RS_Bldg("b_do")), "__/__/____", Format(RS_Bldg("b_do"), "mm/dd/yyyy"))
    txt_totfarea.Text = IIf(IsNull(RS_Bldg("b_totfarea")), "", RS_Bldg("b_totfarea"))
    cmb_stype.Text = IIf(IsNull(RS_Bldg("b_stype")), "", RS_Bldg("b_stype"))
    'txt_bucc.Text = RS_BLDG("b_BUCC")

    If RS_Bldg("b_tax") = 1 Then
        ob_tax.Value = True
    Else
        ob_ex.Value = True
    End If

    txt_qtr.Text = IIf(IsNull(RS_Bldg("b_qtr")), "", RS_Bldg("b_qtr"))
    txt_yr.Text = IIf(IsNull(RS_Bldg("b_yr")), "", RS_Bldg("b_yr"))
    dc_aa.Text = IIf(IsNull(RS_Bldg("b_aa")), "", RS_Bldg("b_aa"))
    txt_aadate.Text = IIf(IsNull(RS_Bldg("b_aadate")), "__/__/____", Format(RS_Bldg("b_aadate"), "mm/dd/yyyy"))
    dc_ra.Text = IIf(IsNull(RS_Bldg("b_ra")), "", RS_Bldg("b_ra"))
    txt_radate.Text = IIf(IsNull(RS_Bldg("b_radate")), "__/__/____", Format(RS_Bldg("b_radate"), "mm/dd/yyyy"))
    dc_ab.Text = IIf(IsNull(RS_Bldg("b_ab")), "", RS_Bldg("b_ab"))
    txt_abdate.Text = IIf(IsNull(RS_Bldg("b_abdate")), "__/__/____", Format(RS_Bldg("b_abdate"), "mm/dd/yyyy"))
    txt_memo.Text = IIf(IsNull(RS_Bldg("b_memo")), "", RS_Bldg("b_memo"))
    txt_eradate.Text = IIf(IsNull(RS_Bldg("b_eradate")), "__/__/____", Format(RS_Bldg("b_eradate"), "mm/dd/yyyy"))
    txt_rpname.Text = IIf(IsNull(RS_Bldg("b_rpname")), "", RS_Bldg("b_rpname"))
    txt_spin.Text = IIf(IsNull(RS_Bldg("b_spin")), "", RS_Bldg("b_spin"))
    txt_std.Text = IIf(IsNull(RS_Bldg("b_std")), "", RS_Bldg("b_std"))
    txt_spav.Text = IIf(IsNull(RS_Bldg("b_spav")), "", RS_Bldg("b_spav"))
    txt_spowner.Text = IIf(IsNull(RS_Bldg("b_spowner")), "", RS_Bldg("b_spowner"))
    txt_sqtr.Text = IIf(IsNull(RS_Bldg("b_sqtr")), "", RS_Bldg("b_sqtr"))
    txt_syear.Text = IIf(IsNull(RS_Bldg("b_syear")), "", RS_Bldg("b_syear"))
    txt_sparea.Text = IIf(IsNull(RS_Bldg("b_sparea")), "", RS_Bldg("b_sparea"))
    txt_rp.Text = IIf(IsNull(RS_Bldg("b_rp")), "", RS_Bldg("b_rp"))
    txt_rpdate.Text = IIf(IsNull(RS_Bldg("b_rpdate")), "__/__/____", Format(RS_Bldg("b_rpdate"), "mm/dd/yyyy"))
    
    Call Get_Info_Grids
Else
    lbl_status.Caption = "New"
    cmd_save.Enabled = True
    cmd_update.Enabled = False
    cmd_delete.Enabled = False
    cmd_taxdec.Enabled = False
    cmd_taxdectc.Enabled = False
End If

Set RS_Owner = Nothing
Set RS_Bldg = Nothing

End Sub

Private Sub Get_Info_Grids()

Dim RS_FA As ADODB.Recordset
Dim i As Long

'get dimension
Set RS_FA = New ADODB.Recordset
RS_FA.Open "SELECT *" & _
    " From tblbuildingfa" & _
    " WHERE (((tblbuildingfa.bf_lnkctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockReadOnly

i = 1
Do While Not RS_FA.EOF

    If i > 1 Then
        fg_Dimension.AddItem ""
    End If
    
    fg_Dimension.TextMatrix(i, 1) = RS_FA("bf_floor")
    fg_Dimension.TextMatrix(i, 2) = RS_FA("bf_area")
    fg_Dimension.TextMatrix(i, 3) = IIf(IsNull(RS_FA("bf_unit")), "", RS_FA("bf_unit"))
    
    i = i + 1
    RS_FA.MoveNext
Loop

Set RS_FA = Nothing

'get structural materials
Set RS_FA = New ADODB.Recordset
RS_FA.Open "SELECT *" & _
    " From tblbuildingsm" & _
    " WHERE (((tblbuildingsm.bsm_lnkctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockReadOnly

i = 1
Do While Not RS_FA.EOF

    If i > 1 Then
        fg_SMaterials.AddItem ""
    End If
    
    fg_SMaterials.TextMatrix(i, 1) = RS_FA("bsm_floor")
    fg_SMaterials.TextMatrix(i, 2) = RS_FA("bsm_spart")
    fg_SMaterials.TextMatrix(i, 3) = RS_FA("bsm_mused")
    
    i = i + 1
    RS_FA.MoveNext
Loop

Set RS_FA = Nothing

'get additional items
Set RS_FA = New ADODB.Recordset
RS_FA.Open "SELECT *" & _
    " From tblbuildingai" & _
    " WHERE (((tblbuildingai.ba_lnkctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockReadOnly

i = 1
Do While Not RS_FA.EOF

    If i > 1 Then
        fg_AItems.AddItem ""
    End If
    
    fg_AItems.TextMatrix(i, 1) = RS_FA("ba_item")
    
    i = i + 1
    RS_FA.MoveNext
Loop

Set RS_FA = Nothing

'get property appraisal
Set RS_FA = New ADODB.Recordset
RS_FA.Open "SELECT *" & _
    " From tblbuildingpa" & _
    " WHERE (((tblbuildingpa.bpa_lnkctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockReadOnly

i = 1
Do While Not RS_FA.EOF

    If i > 1 Then
        fg_PAppraisal.AddItem ""
    End If
    
    fg_PAppraisal.TextMatrix(i, 1) = RS_FA("bpa_desc")
    fg_PAppraisal.TextMatrix(i, 2) = RS_FA("bpa_farea")
    fg_PAppraisal.TextMatrix(i, 3) = RS_FA("bpa_bucc")
    fg_PAppraisal.TextMatrix(i, 4) = RS_FA("bpa_rcom")
    fg_PAppraisal.TextMatrix(i, 5) = RS_FA("bpa_mvalue")
    fg_PAppraisal.TextMatrix(i, 6) = RS_FA("bpa_drate")
    fg_PAppraisal.TextMatrix(i, 7) = RS_FA("bpa_dcost")
    fg_PAppraisal.TextMatrix(i, 8) = RS_FA("bpa_dmvalue")
    fg_PAppraisal.TextMatrix(i, 9) = RS_FA("bpa_alevel")
    fg_PAppraisal.TextMatrix(i, 10) = RS_FA("bpa_avalue")
    
    i = i + 1
    RS_FA.MoveNext
Loop

Set RS_FA = Nothing

'get cost of additional items
Set RS_FA = New ADODB.Recordset
RS_FA.Open "SELECT *" & _
    " From tblbuildingcai" & _
    " WHERE (((tblbuildingcai.bai_lnkctrlno)=" & lID & "))", oCon_Svr, adOpenStatic, adLockReadOnly

i = 1
Do While Not RS_FA.EOF

    If i > 1 Then
        fg_CAItems.AddItem ""
    End If
    
    fg_CAItems.TextMatrix(i, 1) = RS_FA("bai_desc")
    fg_CAItems.TextMatrix(i, 2) = RS_FA("bai_bucc")
    fg_CAItems.TextMatrix(i, 3) = RS_FA("bai_brate")
    fg_CAItems.TextMatrix(i, 4) = RS_FA("bai_buvalue")
    fg_CAItems.TextMatrix(i, 5) = RS_FA("bai_farea")
    fg_CAItems.TextMatrix(i, 6) = RS_FA("bai_mvalue")
    fg_CAItems.TextMatrix(i, 7) = RS_FA("bai_drate")
    fg_CAItems.TextMatrix(i, 8) = RS_FA("bai_dcost")
    fg_CAItems.TextMatrix(i, 9) = RS_FA("bai_dmvalue")
    fg_CAItems.TextMatrix(i, 10) = RS_FA("bai_alevel")
    fg_CAItems.TextMatrix(i, 11) = RS_FA("bai_avalue")
    
    i = i + 1
    RS_FA.MoveNext
Loop

Set RS_FA = Nothing

Call Get_PAssessment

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

End Sub

Private Sub Get_LandDetails(pstat As String)

Dim RS_Land As ADODB.Recordset
Dim lPin As String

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
    
    RS_Land.Open "SELECT tblland.lnd_pin, tblland.lnd_opin, tblland.lnd_arp, tblowner.ownr_name, tblowner.ownr_address, tblowner.ownr_tin, tblowner.ownr_telno, tblland.lnd_oct, tblland.lnd_lot, tblland.lnd_ctrlno, tblland.lnd_plstreet" & _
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
    If cmb_status.Text = "Owned" And lbl_status.Caption = "New" Then
            'txt_lowner.Text = RS_Land("ownr_name")
        cmb_owners.Text = RS_Land("ownr_name")
        txt_address.Text = RS_Land("ownr_address")
        txt_tin.Text = RS_Land("ownr_tin")
        txt_telno.Text = RS_Land("ownr_telno")
    End If
    
    txt_lowner.Text = RS_Land("ownr_name")
    txt_loct.Text = IIf(IsNull(RS_Land("lnd_oct")), "", RS_Land("lnd_oct"))
    txt_llot.Text = IIf(IsNull(RS_Land("lnd_lot")), "", RS_Land("lnd_lot"))
    txt_ltd.Text = RS_Land("lnd_arp")
    txt_plstreet.Text = IIf(IsNull(RS_Land("lnd_plstreet")), "", RS_Land("lnd_plstreet"))
    
    
    'If cmb_status.Text = "Owned" Then
    '    cmb_owners.Text = RS_Land("ownr_name")
    'End If
Else
    txt_pin.SetFocus
End If

Set RS_Land = Nothing

End Sub

Private Sub txt_BUCC_LostFocus()
    'pBUCC = Split(txt_BUCC.Text, ",")
End Sub

Private Sub txt_cc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_co_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_dc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_do_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_eradate_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_memo_KeyUp(KeyCode As MSForms.ReturnInteger, Shift As Integer)

If KeyCode = 112 Then
    'pOwnerLkp = 2
    'frm_LANDMLIST.Show 1, Me
    frm_memoranda.pOwner = "B"
    frm_memoranda.Show 1, Me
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
    If cmb_owners.Text <> "" Then
        Call Clear_Fields
    End If
    
    Select Case cmb_status.Text
        Case "Owned"
            txt_opin.Mask = pMask & ".###.##.###.####"
            txt_opin.Text = pMask & ".___.__.___.____"
        Case "Not Owned"
            txt_opin.Mask = pMask & ".###.##.(###).####"
            txt_opin.Text = pMask & ".___.__.(___).____"
    End Select
End Sub

Private Sub Clear_Fields()

lbl_status.Caption = ""
Me.Caption = "Building Module"

txt_tcode.Locked = False

'txt_arp.Text = ""
'txt_tcode.Text = ""
'txt_vs.Text = ""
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
cmb_class.Text = ""
txt_loct.Text = ""
txt_llot.Text = ""
txt_ltd.Text = ""
txt_larea.Text = ""
txt_lbldg.Text = ""
cmb_actualuse.Text = ""
txt_bpermit.Text = ""
txt_cct.Text = ""
txt_bage.Text = ""
txt_nstorey.Text = ""
txt_cc.Text = "__/__/____"
txt_dc.Text = "__/__/____"
txt_co.Text = "__/__/____"
txt_do.Text = "__/__/____"
txt_totfarea.Text = ""
cmb_stype.Text = ""
txt_bucc.Text = ""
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

Call Populate_Grids
Call Populate_PAssessment

End Sub

Private Sub txt_pin_GotFocus()
    txt_pin.SelStart = 0
    txt_pin.SelLength = Len(txt_pin.Text)
End Sub

Private Sub txt_PIN_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txt_pin_LostFocus()

'If txt_arp.Text <> "" Then
'    Call txt_arp_LostFocus
'End If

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

Private Sub txt_vs_Change()
    txt_vs.Text = StrConv(txt_vs.Text, vbUpperCase)
End Sub
