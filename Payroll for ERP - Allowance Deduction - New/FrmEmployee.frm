VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "newdatec.ocx"
Object = "{4FA875B7-EC86-11D4-91BA-000021F158E4}#1.0#0"; "NumberC.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmEmployee 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   5  'Sizable ToolWindow
   ClientHeight    =   9300
   ClientLeft      =   120
   ClientTop       =   120
   ClientWidth     =   15150
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Cambria"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9300
   ScaleWidth      =   15150
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtReq 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7680
      TabIndex        =   214
      Top             =   600
      Visible         =   0   'False
      Width           =   3375
   End
   Begin VB.PictureBox PicTitle 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   120
      ScaleHeight     =   585
      ScaleWidth      =   14865
      TabIndex        =   75
      Top             =   1080
      Width           =   14895
      Begin VB.TextBox txtSname 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   9480
         TabIndex        =   100
         Top             =   120
         Width           =   1935
      End
      Begin VB.TextBox txtFname 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6240
         TabIndex        =   99
         Top             =   120
         Width           =   1935
      End
      Begin VB.TextBox txtCompId 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   12720
         TabIndex        =   2
         Top             =   120
         Width           =   1695
      End
      Begin VB.TextBox txtEName 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2760
         TabIndex        =   1
         Top             =   120
         Width           =   2055
      End
      Begin VB.ComboBox CmbPrefix 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "FrmEmployee.frx":0000
         Left            =   720
         List            =   "FrmEmployee.frx":000D
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   120
         Width           =   855
      End
      Begin VB.Label Label24 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Prefix"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   120
         TabIndex        =   163
         Top             =   120
         Width           =   510
      End
      Begin VB.Label Label35 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Last Name"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   8400
         TabIndex        =   102
         Top             =   120
         Width           =   870
      End
      Begin VB.Label Label34 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Middle Name"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   4920
         TabIndex        =   101
         Top             =   120
         Width           =   1110
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Empid"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   12000
         TabIndex        =   77
         Top             =   120
         Width           =   615
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "First Name"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   1680
         TabIndex        =   76
         Top             =   120
         Width           =   900
      End
   End
   Begin VB.PictureBox PicHeader 
      Appearance      =   0  'Flat
      BackColor       =   &H0080FFFF&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   15345
      TabIndex        =   73
      Top             =   0
      Width           =   15375
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   14610
         TabIndex        =   86
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmEmployee.frx":0023
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1312098
      End
      Begin VB.Label lblMode 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "View Mode"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   13320
         TabIndex        =   78
         Top             =   105
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Employee Master "
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   615
         Left            =   2640
         TabIndex        =   74
         Top             =   0
         Width           =   9135
      End
   End
   Begin VB.PictureBox PicBottom 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      ForeColor       =   &H80000008&
      Height          =   600
      Left            =   -120
      ScaleHeight     =   570
      ScaleWidth      =   15585
      TabIndex        =   29
      Top             =   8750
      Width           =   15615
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   14180
         TabIndex        =   80
         Top             =   15
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmEmployee.frx":07E1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1705978
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   13080
         TabIndex        =   81
         Top             =   15
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmEmployee.frx":0F9F
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1705978
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   2175
         TabIndex        =   82
         Top             =   15
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "FrmEmployee.frx":14F1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1705978
      End
      Begin XButtons.XButton cmdChange 
         Height          =   465
         Left            =   1080
         TabIndex        =   83
         Top             =   15
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "C&hange"
         Picture         =   "FrmEmployee.frx":1B1F
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1705978
      End
      Begin XButtons.XButton cmdAdd 
         Height          =   465
         Left            =   120
         TabIndex        =   84
         Top             =   15
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Add"
         Picture         =   "FrmEmployee.frx":1EF1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1705978
      End
      Begin XButtons.XButton CmdFind 
         Height          =   465
         Left            =   6720
         TabIndex        =   85
         Top             =   15
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Find"
         Picture         =   "FrmEmployee.frx":22C3
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1705978
      End
   End
   Begin XButtons.XButton CmdGen 
      Height          =   465
      Left            =   120
      TabIndex        =   91
      Top             =   600
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Personal Info"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   854632
   End
   Begin XButtons.XButton CmdBasic 
      Height          =   465
      Left            =   1440
      TabIndex        =   92
      Top             =   600
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Official Info"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   854632
   End
   Begin XButtons.XButton CmdQualification 
      Height          =   465
      Left            =   2760
      TabIndex        =   93
      Top             =   600
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Addons"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   854632
   End
   Begin XButtons.XButton CmdDeduction 
      Height          =   465
      Left            =   3960
      TabIndex        =   94
      Top             =   600
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Family/Leave Info"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   854632
   End
   Begin XButtons.XButton XButton2 
      Height          =   345
      Left            =   11160
      TabIndex        =   215
      Top             =   600
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   609
      ForeColor       =   0
      Caption         =   "Pick Requirement"
      BackColor       =   12640511
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   854632
   End
   Begin VB.PictureBox PicAddon 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      ForeColor       =   &H80000008&
      Height          =   6945
      Left            =   120
      ScaleHeight     =   6915
      ScaleWidth      =   14865
      TabIndex        =   164
      Top             =   1680
      Width           =   14895
      Begin VB.Frame Frame5 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   11280
         TabIndex        =   217
         Top             =   720
         Width           =   3015
         Begin VB.OptionButton OptReqNo 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "No"
            BeginProperty Font 
               Name            =   "Segoe UI Semibold"
               Size            =   9.75
               Charset         =   0
               Weight          =   600
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   1080
            TabIndex        =   219
            Top             =   -25
            Width           =   975
         End
         Begin VB.OptionButton OptReqYes 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "Yes"
            BeginProperty Font 
               Name            =   "Segoe UI Semibold"
               Size            =   9.75
               Charset         =   0
               Weight          =   600
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   0
            TabIndex        =   218
            Top             =   -25
            Width           =   975
         End
      End
      Begin VB.ComboBox cmbAddon 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   240
         TabIndex        =   165
         Top             =   1440
         Visible         =   0   'False
         Width           =   2535
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
         Height          =   6015
         Left            =   120
         TabIndex        =   166
         Top             =   600
         Width           =   10095
         _ExtentX        =   17806
         _ExtentY        =   10610
         _Version        =   393216
         Cols            =   5
         RowHeightMin    =   400
         BackColorFixed  =   14737632
         BackColorBkg    =   16777215
         Appearance      =   0
         FormatString    =   "Sno|  Heading |  Value | Type | Reqd."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   5
      End
      Begin VB.Label Label95 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Requirement Validate ?"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   14.25
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   330
         Left            =   11160
         TabIndex        =   220
         Top             =   120
         Width           =   3015
      End
      Begin VB.Label lbl 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Additional Fields :"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   167
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.PictureBox PicPersonal 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      ForeColor       =   &H00000000&
      Height          =   6945
      Left            =   120
      ScaleHeight     =   6915
      ScaleWidth      =   14865
      TabIndex        =   37
      Top             =   1680
      Width           =   14895
      Begin VB.TextBox txtTotLoanAmt 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   11880
         TabIndex        =   188
         Top             =   5715
         Width           =   2055
      End
      Begin VB.TextBox txtTDSAmt 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   11880
         TabIndex        =   187
         Top             =   6165
         Width           =   2055
      End
      Begin VB.TextBox txtMaxLoanAmt 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   11880
         TabIndex        =   186
         Top             =   5280
         Width           =   2055
      End
      Begin VB.ComboBox cmbBlood 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "FrmEmployee.frx":2695
         Left            =   11880
         List            =   "FrmEmployee.frx":26B1
         Sorted          =   -1  'True
         TabIndex        =   182
         Top             =   4875
         Width           =   1935
      End
      Begin VB.Frame Frame3 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   1680
         TabIndex        =   178
         Top             =   6195
         Width           =   2775
         Begin VB.OptionButton OptForeign 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "Foreign"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   1080
            TabIndex        =   180
            Top             =   0
            Width           =   975
         End
         Begin VB.OptionButton OptLocal 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "Local"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   0
            TabIndex        =   179
            Top             =   0
            Width           =   975
         End
      End
      Begin VB.TextBox CmbNState 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6720
         MaxLength       =   15
         TabIndex        =   162
         Top             =   2520
         Width           =   3015
      End
      Begin VB.TextBox CmbLState 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         MaxLength       =   15
         TabIndex        =   161
         Top             =   2520
         Width           =   3015
      End
      Begin VB.TextBox cmbNcity 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6720
         MaxLength       =   50
         TabIndex        =   160
         Top             =   1755
         Width           =   3015
      End
      Begin VB.TextBox cmblCity 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   159
         Top             =   1755
         Width           =   3015
      End
      Begin VB.PictureBox Image1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   2340
         Left            =   12720
         ScaleHeight     =   2310
         ScaleWidth      =   2010
         TabIndex        =   87
         Top             =   120
         Width           =   2040
      End
      Begin MSComDlg.CommonDialog dlgDialog 
         Left            =   12840
         Top             =   120
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.TextBox txtNFaxNo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6720
         MaxLength       =   15
         TabIndex        =   17
         Top             =   3765
         Width           =   3015
      End
      Begin VB.TextBox TxtLAdrl1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   3
         Top             =   480
         Width           =   3015
      End
      Begin VB.TextBox TxtLAdrl2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   4
         Top             =   900
         Width           =   3015
      End
      Begin VB.TextBox TxtLAdrl3 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   5
         Top             =   1335
         Width           =   3015
      End
      Begin VB.ComboBox CmbLCountry 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1680
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   2955
         Width           =   3015
      End
      Begin VB.TextBox TxtNAdrl1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6720
         MaxLength       =   50
         TabIndex        =   11
         Top             =   480
         Width           =   3015
      End
      Begin VB.TextBox TxtNAdrl2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6720
         MaxLength       =   50
         TabIndex        =   12
         Top             =   900
         Width           =   3015
      End
      Begin VB.TextBox TxtNAdrl3 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6720
         MaxLength       =   50
         TabIndex        =   13
         Top             =   1335
         Width           =   3015
      End
      Begin VB.ComboBox CmbNCountry 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   6720
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   2955
         Width           =   3015
      End
      Begin VB.TextBox txtLPin 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         MaxLength       =   15
         TabIndex        =   6
         Top             =   2145
         Width           =   3015
      End
      Begin VB.TextBox txtNPin 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6720
         MaxLength       =   15
         TabIndex        =   14
         Top             =   2145
         Width           =   3015
      End
      Begin VB.TextBox txtLocalTelNo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         MaxLength       =   15
         TabIndex        =   8
         Top             =   3360
         Width           =   3015
      End
      Begin VB.TextBox TxtNTelNo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6720
         MaxLength       =   15
         TabIndex        =   16
         Top             =   3360
         Width           =   3015
      End
      Begin VB.Frame FrameGender 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   6720
         TabIndex        =   44
         Top             =   5295
         Width           =   2775
         Begin VB.OptionButton OptMale 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "Male"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   0
            TabIndex        =   21
            Top             =   0
            Width           =   975
         End
         Begin VB.OptionButton OptFemale 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "Female"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   1080
            TabIndex        =   45
            Top             =   0
            Width           =   975
         End
      End
      Begin VB.Frame Frame1 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   42
         Top             =   5715
         Width           =   2655
         Begin VB.OptionButton OptMarriedNo 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "No"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   1080
            TabIndex        =   43
            Top             =   -25
            Width           =   975
         End
         Begin VB.OptionButton OptMarriedYes 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "Yes"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   0
            TabIndex        =   18
            Top             =   -25
            Width           =   975
         End
      End
      Begin VB.Frame Frame2 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   6720
         TabIndex        =   40
         Top             =   6195
         Width           =   3015
         Begin VB.OptionButton OptWorking 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "Working"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   0
            TabIndex        =   19
            Top             =   0
            Width           =   975
         End
         Begin VB.OptionButton OptLeft 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "Left"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   1080
            TabIndex        =   41
            Top             =   0
            Width           =   975
         End
      End
      Begin VB.Frame Frame4 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1680
         TabIndex        =   38
         Top             =   5775
         Width           =   3015
         Begin VB.OptionButton OptSeniorYes 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "Yes"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   225
            Left            =   0
            TabIndex        =   20
            Top             =   0
            Width           =   855
         End
         Begin VB.OptionButton OptSeniorNo 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            Caption         =   "No"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   225
            Left            =   960
            TabIndex        =   39
            Top             =   0
            Width           =   615
         End
      End
      Begin VB.TextBox txtEmail 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   23
         Top             =   5295
         Width           =   3015
      End
      Begin VB.ComboBox CmbReligion 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1680
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   4875
         Width           =   3015
      End
      Begin VB.TextBox TxtLFaxNO 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         MaxLength       =   15
         TabIndex        =   9
         Top             =   3765
         Width           =   3015
      End
      Begin XButtons.XButton cmdRefresh 
         Height          =   270
         Left            =   8280
         TabIndex        =   10
         Top             =   120
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   476
         ForeColor       =   0
         Caption         =   "Same as Local"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1509032
      End
      Begin XButtons.XButton Command1 
         Height          =   405
         Left            =   12720
         TabIndex        =   88
         Top             =   2520
         Width           =   2040
         _ExtentX        =   3598
         _ExtentY        =   714
         ForeColor       =   0
         Caption         =   "Select &Image"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1509032
      End
      Begin NewDateC.NewDate txtBirthDate 
         Height          =   330
         Left            =   6720
         TabIndex        =   157
         Top             =   4875
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin VB.Shape Shape3 
         Height          =   2805
         Left            =   9840
         Top             =   4250
         Width           =   15
      End
      Begin VB.Label Label43 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Monthly TDS Amt"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   10080
         TabIndex        =   185
         Top             =   6165
         Width           =   1815
      End
      Begin VB.Label Label42 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Total Loan Amount"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   10080
         TabIndex        =   184
         Top             =   5715
         Width           =   1575
      End
      Begin VB.Label Label41 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Max Loan Amount"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   10080
         TabIndex        =   183
         Top             =   5295
         Width           =   1575
      End
      Begin VB.Label Label38 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Blood Group"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   10080
         TabIndex        =   181
         Top             =   4875
         Width           =   1095
      End
      Begin VB.Label Label29 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Type of Emp"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   177
         Top             =   6195
         Width           =   1095
      End
      Begin VB.Label Label47 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Birth Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   5160
         TabIndex        =   158
         Top             =   4875
         Width           =   1335
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   14895
         Y1              =   4245
         Y2              =   4245
      End
      Begin VB.Label Label28 
         BackStyle       =   0  'Transparent
         Caption         =   "Other Details :-"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   72
         Top             =   4440
         Width           =   2055
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 1"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   71
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 2"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   70
         Top             =   900
         Width           =   1455
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 3"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   69
         Top             =   1335
         Width           =   1455
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "City"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   68
         Top             =   1755
         Width           =   1215
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "State"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   67
         Top             =   2550
         Width           =   1215
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Country"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   66
         Top             =   2955
         Width           =   1215
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Local Address :-"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   65
         Top             =   120
         Width           =   2055
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 1"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   64
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label11 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 2"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   63
         Top             =   900
         Width           =   1455
      End
      Begin VB.Label Label12 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 3"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   62
         Top             =   1335
         Width           =   1455
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "City"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   61
         Top             =   1755
         Width           =   1215
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "State"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   60
         Top             =   2550
         Width           =   1215
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Country"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   59
         Top             =   2955
         Width           =   1215
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Native Address :-"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   5160
         TabIndex        =   58
         Top             =   120
         Width           =   2055
      End
      Begin VB.Shape Shape2 
         BorderWidth     =   2
         Height          =   3015
         Left            =   12240
         Shape           =   1  'Square
         Top             =   0
         Width           =   15
      End
      Begin VB.Label Label17 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Pin No"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   57
         Top             =   2145
         Width           =   1215
      End
      Begin VB.Label Label18 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Pin No"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   56
         Top             =   2145
         Width           =   1215
      End
      Begin VB.Label Label20 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Tel. No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   55
         Top             =   3360
         Width           =   1095
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fax No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   54
         Top             =   3765
         Width           =   1095
      End
      Begin VB.Label Label22 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Tel. No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   53
         Top             =   3360
         Width           =   1095
      End
      Begin VB.Label Label23 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fax No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   52
         Top             =   3765
         Width           =   1095
      End
      Begin VB.Label Label31 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Email Id"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   51
         Top             =   5295
         Width           =   1095
      End
      Begin VB.Label Label33 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Religion"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   50
         Top             =   4875
         Width           =   1095
      End
      Begin VB.Label Label25 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Gender"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   49
         Top             =   5295
         Width           =   1095
      End
      Begin VB.Label Label26 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Married"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   48
         Top             =   5715
         Width           =   1095
      End
      Begin VB.Label Label27 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   47
         Top             =   6195
         Width           =   1095
      End
      Begin VB.Label Label30 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Senior Citizen"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   46
         Top             =   5715
         Width           =   1095
      End
      Begin VB.Shape Shape1 
         Height          =   4245
         Left            =   12480
         Top             =   0
         Width           =   15
      End
      Begin VB.Shape Shape4 
         Height          =   7005
         Left            =   4920
         Top             =   0
         Width           =   15
      End
   End
   Begin VB.PictureBox PicDed 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   6975
      Left            =   120
      ScaleHeight     =   6945
      ScaleWidth      =   14865
      TabIndex        =   112
      Top             =   1680
      Visible         =   0   'False
      Width           =   14895
      Begin Numbers.NumberC TxtValue 
         Height          =   345
         Left            =   1800
         TabIndex        =   176
         Top             =   1080
         Visible         =   0   'False
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   609
         Decimals        =   1
         CheckRange      =   -1  'True
         HighValue       =   "999999"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   0
         BackColor       =   16772846
      End
      Begin VB.PictureBox Picuncheck 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   400
         Left            =   5400
         Picture         =   "FrmEmployee.frx":26D7
         ScaleHeight     =   375
         ScaleWidth      =   390
         TabIndex        =   175
         Top             =   3240
         Visible         =   0   'False
         Width           =   420
      End
      Begin VB.PictureBox Piccheck 
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   400
         Left            =   4800
         Picture         =   "FrmEmployee.frx":2A19
         ScaleHeight     =   375
         ScaleWidth      =   360
         TabIndex        =   174
         Top             =   3240
         Visible         =   0   'False
         Width           =   390
      End
      Begin VB.ComboBox CmbBranch 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "FrmEmployee.frx":2D5B
         Left            =   3720
         List            =   "FrmEmployee.frx":2D62
         Sorted          =   -1  'True
         TabIndex        =   172
         Top             =   1080
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.ComboBox CmbLeave 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1680
         Sorted          =   -1  'True
         TabIndex        =   169
         Top             =   3240
         Width           =   1935
      End
      Begin MSComCtl2.MonthView CalFBirth 
         Height          =   2610
         Left            =   3000
         TabIndex        =   113
         Top             =   4125
         Visible         =   0   'False
         Width           =   2880
         _ExtentX        =   5080
         _ExtentY        =   4604
         _Version        =   393216
         ForeColor       =   -2147483630
         BackColor       =   12632064
         BorderStyle     =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartOfWeek     =   116588545
         TitleBackColor  =   12632064
         TitleForeColor  =   0
         TrailingForeColor=   -2147483635
         CurrentDate     =   41362
         MinDate         =   2
      End
      Begin VB.ComboBox CmbRelation 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   3000
         Sorted          =   -1  'True
         TabIndex        =   118
         Text            =   "CmbRelation"
         Top             =   4350
         Width           =   1935
      End
      Begin VB.TextBox txtFamilyName 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6720
         TabIndex        =   117
         Top             =   4320
         Width           =   3015
      End
      Begin VB.TextBox TxtfOccupation 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   11040
         TabIndex        =   116
         Top             =   4320
         Width           =   3615
      End
      Begin VB.ComboBox CmbFBirthCountry 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   6720
         Sorted          =   -1  'True
         TabIndex        =   115
         Text            =   "CmbFBirthCountry"
         Top             =   4770
         Width           =   3015
      End
      Begin VB.TextBox txtFBirthDt 
         Appearance      =   0  'Flat
         BackColor       =   &H00F2EADD&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3000
         TabIndex        =   114
         Top             =   4770
         Width           =   1215
      End
      Begin XButtons.XButton CmdFAdd 
         Height          =   345
         Left            =   12360
         TabIndex        =   119
         Top             =   4800
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "&Add"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3213732
      End
      Begin XButtons.XButton CmdFEdit 
         Height          =   345
         Left            =   13080
         TabIndex        =   120
         Top             =   4800
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "&Edit"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3213732
      End
      Begin XButtons.XButton CmdFDel 
         Height          =   345
         Left            =   13800
         TabIndex        =   121
         Top             =   4800
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "Remove"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3213732
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridFamily 
         Height          =   1575
         Left            =   1800
         TabIndex        =   122
         Top             =   5280
         Width           =   12855
         _ExtentX        =   22675
         _ExtentY        =   2778
         _Version        =   393216
         Cols            =   6
         RowHeightMin    =   300
         BackColorFixed  =   16761024
         ForeColorFixed  =   0
         BackColorBkg    =   16777215
         GridColorFixed  =   0
         GridColorUnpopulated=   0
         GridLinesFixed  =   1
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   "|  Relation                    |   Name Of Family Member    |    Occupation        |  Date of Birth     |    Country "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   6
         _Band(0).TextStyleBand=   0
      End
      Begin XButtons.XButton XButton1 
         Height          =   345
         Left            =   3720
         TabIndex        =   171
         Top             =   3240
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "&Add"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3213732
      End
      Begin NewDateC.NewDate NewDate 
         Height          =   330
         Left            =   4800
         TabIndex        =   173
         Top             =   1080
         Visible         =   0   'False
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridLeave 
         Height          =   3015
         Left            =   120
         TabIndex        =   168
         Top             =   120
         Width           =   14535
         _ExtentX        =   25638
         _ExtentY        =   5318
         _Version        =   393216
         Cols            =   12
         RowHeightMin    =   400
         BackColorFixed  =   16761024
         ForeColorFixed  =   0
         BackColorBkg    =   16777215
         GridColorFixed  =   0
         GridColorUnpopulated=   0
         GridLinesFixed  =   1
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   $"FrmEmployee.frx":2D6A
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   12
         _Band(0).TextStyleBand=   0
      End
      Begin VB.Label Label36 
         BackStyle       =   0  'Transparent
         Caption         =   "Leaves"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   240
         TabIndex        =   170
         Top             =   3240
         Width           =   1215
      End
      Begin VB.Label Label69 
         BackStyle       =   0  'Transparent
         Caption         =   "Family Info :-"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   128
         Top             =   4350
         Width           =   1215
      End
      Begin VB.Label Label70 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Relation"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1800
         TabIndex        =   127
         Top             =   4350
         Width           =   975
      End
      Begin VB.Label Label71 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Name"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   126
         Top             =   4320
         Width           =   1335
      End
      Begin VB.Label Label73 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Date of Birth"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1800
         TabIndex        =   125
         Top             =   4770
         Width           =   1095
      End
      Begin VB.Label Label74 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Occupation"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   9960
         TabIndex        =   124
         Top             =   4320
         Width           =   1455
      End
      Begin VB.Label Label75 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Country of Birth"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   123
         Top             =   4770
         Width           =   1455
      End
      Begin VB.Line Line4 
         X1              =   0
         X2              =   15000
         Y1              =   4200
         Y2              =   4200
      End
   End
   Begin VB.PictureBox PicBasic 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   6945
      Left            =   120
      ScaleHeight     =   6915
      ScaleWidth      =   14865
      TabIndex        =   30
      Top             =   1680
      Width           =   14895
      Begin VB.TextBox txtContract 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7440
         TabIndex        =   201
         Top             =   6360
         Width           =   2175
      End
      Begin VB.TextBox txtLic 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7440
         TabIndex        =   200
         Top             =   5880
         Width           =   2175
      End
      Begin VB.TextBox txtVisa 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7440
         TabIndex        =   199
         Top             =   5400
         Width           =   2175
      End
      Begin VB.TextBox txtPassport 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7440
         TabIndex        =   198
         Top             =   4920
         Width           =   2175
      End
      Begin VB.TextBox txtPermit 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7440
         TabIndex        =   197
         Top             =   4440
         Width           =   2175
      End
      Begin VB.TextBox txtCitizen 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7440
         TabIndex        =   190
         Top             =   3555
         Width           =   2175
      End
      Begin VB.ComboBox txtBankName 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   6000
         Sorted          =   -1  'True
         TabIndex        =   189
         Top             =   2760
         Width           =   4215
      End
      Begin VB.CheckBox chkPf 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Caption         =   "PF Applicable"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   120
         TabIndex        =   140
         Top             =   3555
         Width           =   1815
      End
      Begin VB.CheckBox chkFPF 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Caption         =   "FPF Applicable"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   139
         Top             =   3990
         Width           =   1575
      End
      Begin VB.CheckBox ChkESIC 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Caption         =   "ESIC Applicable"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   138
         Top             =   4440
         Width           =   1575
      End
      Begin VB.TextBox txtPFNO 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2760
         TabIndex        =   137
         Top             =   3555
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.TextBox txtfpfno 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2760
         TabIndex        =   136
         Top             =   3990
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.TextBox txtESICNo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2760
         TabIndex        =   135
         Top             =   4440
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.CheckBox chkPtno 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Caption         =   "Profession Tax"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   120
         TabIndex        =   134
         Top             =   4920
         Width           =   1695
      End
      Begin VB.TextBox txtPTNo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2760
         TabIndex        =   133
         Top             =   4920
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.CheckBox chkTDS 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Caption         =   "TDS"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   120
         TabIndex        =   132
         Top             =   5400
         Width           =   1695
      End
      Begin VB.TextBox txtPANNO 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2760
         TabIndex        =   131
         Top             =   5400
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.CheckBox ChkLWF 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Caption         =   "LWF"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   120
         TabIndex        =   130
         Top             =   5880
         Width           =   1695
      End
      Begin VB.TextBox txtLWFNo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2760
         TabIndex        =   129
         Top             =   5880
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.ComboBox CmbPaymentmode 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "FrmEmployee.frx":2E33
         Left            =   2760
         List            =   "FrmEmployee.frx":2E40
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   107
         Top             =   2760
         Width           =   1695
      End
      Begin VB.TextBox txtAccNo 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   11280
         TabIndex        =   106
         Top             =   2760
         Width           =   3375
      End
      Begin VB.TextBox txtBasic 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6960
         TabIndex        =   105
         Top             =   1920
         Width           =   1335
      End
      Begin VB.ComboBox CmbCategory 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   103
         Top             =   480
         Width           =   3135
      End
      Begin VB.ComboBox CmbWH1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "FrmEmployee.frx":2E5C
         Left            =   6975
         List            =   "FrmEmployee.frx":2E78
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   96
         Top             =   480
         Width           =   3375
      End
      Begin VB.ComboBox CmbWh2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "FrmEmployee.frx":2EC4
         Left            =   6960
         List            =   "FrmEmployee.frx":2EE0
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   95
         Top             =   915
         Width           =   3375
      End
      Begin VB.ComboBox CmbShift 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   89
         Top             =   7080
         Visible         =   0   'False
         Width           =   3135
      End
      Begin VB.ComboBox CmbSalType 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "FrmEmployee.frx":2F2C
         Left            =   6960
         List            =   "FrmEmployee.frx":2F3C
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Top             =   1320
         Width           =   3375
      End
      Begin VB.ComboBox CmbGrade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1935
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   27
         Top             =   2235
         Width           =   3135
      End
      Begin VB.ComboBox CmbPost 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1935
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   26
         Top             =   1800
         Width           =   3135
      End
      Begin VB.ComboBox CmbPostJoin 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1935
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Top             =   1395
         Width           =   3135
      End
      Begin VB.ComboBox CmbDepartment 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1935
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   960
         Width           =   3135
      End
      Begin NewDateC.NewDate txtJoinDate 
         Height          =   330
         Left            =   12480
         TabIndex        =   147
         Top             =   480
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtReviewDate 
         Height          =   330
         Left            =   12480
         TabIndex        =   148
         Top             =   1320
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtLeaveDate 
         Height          =   330
         Left            =   12480
         TabIndex        =   149
         Top             =   2160
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtRetireDate 
         Height          =   330
         Left            =   12480
         TabIndex        =   150
         Top             =   1755
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtIncDate 
         Height          =   330
         Left            =   12480
         TabIndex        =   151
         Top             =   915
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtPermitIssueDt 
         Height          =   330
         Left            =   10320
         TabIndex        =   204
         Top             =   4440
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtVisaIssueDt 
         Height          =   330
         Left            =   10320
         TabIndex        =   205
         Top             =   5400
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtContractIssueDt 
         Height          =   330
         Left            =   10320
         TabIndex        =   206
         Top             =   6360
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtLicIssuedt 
         Height          =   330
         Left            =   10320
         TabIndex        =   207
         Top             =   5880
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtPassportIssueDt 
         Height          =   330
         Left            =   10320
         TabIndex        =   208
         Top             =   4920
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtPermitExpDt 
         Height          =   330
         Left            =   12840
         TabIndex        =   209
         Top             =   4440
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtVisaexpDt 
         Height          =   330
         Left            =   12840
         TabIndex        =   210
         Top             =   5400
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtContractexpdt 
         Height          =   330
         Left            =   12840
         TabIndex        =   211
         Top             =   6360
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtLicExpDt 
         Height          =   330
         Left            =   12840
         TabIndex        =   212
         Top             =   5880
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin NewDateC.NewDate txtPassportExpDt 
         Height          =   330
         Left            =   12840
         TabIndex        =   213
         Top             =   4920
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   582
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartDate       =   41498
         LastDate        =   41498
         Text            =   "29/03/03"
      End
      Begin VB.Label Label67 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Expiry Date "
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   12840
         TabIndex        =   203
         Top             =   3960
         Width           =   1575
      End
      Begin VB.Label Label66 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Issue Date "
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   10320
         TabIndex        =   202
         Top             =   3960
         Width           =   1575
      End
      Begin VB.Label Label64 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Contract No:"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5760
         TabIndex        =   196
         Top             =   6360
         Width           =   1575
      End
      Begin VB.Label Label60 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Driving Licence No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5760
         TabIndex        =   195
         Top             =   5880
         Width           =   1575
      End
      Begin VB.Label Label59 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Visa No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5760
         TabIndex        =   194
         Top             =   5400
         Width           =   1575
      End
      Begin VB.Label Label58 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Passport No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5760
         TabIndex        =   193
         Top             =   4920
         Width           =   1575
      End
      Begin VB.Label Label52 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Permit Number"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5760
         TabIndex        =   192
         Top             =   4440
         Width           =   1575
      End
      Begin VB.Label Label45 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Citizen ID Number"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5760
         TabIndex        =   191
         Top             =   3555
         Width           =   1575
      End
      Begin VB.Shape Shape7 
         Height          =   3735
         Left            =   5640
         Top             =   3240
         Width           =   15
      End
      Begin VB.Label Label48 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Join Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   10680
         TabIndex        =   156
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label49 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Leave Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   10680
         TabIndex        =   155
         Top             =   2160
         Width           =   1335
      End
      Begin VB.Label Label50 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Retirement Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   10680
         TabIndex        =   154
         Top             =   1755
         Width           =   1335
      End
      Begin VB.Label Label51 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Incriment Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   10680
         TabIndex        =   153
         Top             =   915
         Width           =   1575
      End
      Begin VB.Label Label46 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Review Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   10680
         TabIndex        =   152
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label lblPf 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "PF No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1920
         TabIndex        =   146
         Top             =   3555
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblFPFNO 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "FPF No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1920
         TabIndex        =   145
         Top             =   3990
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblESICNO 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "ESIC No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1920
         TabIndex        =   144
         Top             =   4440
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblPTNO 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "P.T.No"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1920
         TabIndex        =   143
         Top             =   4920
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblPanno 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "PAN No"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   1920
         TabIndex        =   142
         Top             =   5400
         Visible         =   0   'False
         Width           =   645
      End
      Begin VB.Label lblLWFNO 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "LWF No"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   1920
         TabIndex        =   141
         Top             =   5880
         Visible         =   0   'False
         Width           =   645
      End
      Begin VB.Line Line6 
         X1              =   0
         X2              =   15000
         Y1              =   3240
         Y2              =   3240
      End
      Begin VB.Label Label65 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Mode Of Payment"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   111
         Top             =   2760
         Width           =   1575
      End
      Begin VB.Label Label37 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Bank Name"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4800
         TabIndex        =   110
         Top             =   2760
         Width           =   975
      End
      Begin VB.Label Label39 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Acc No."
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   10320
         TabIndex        =   109
         Top             =   2760
         Width           =   975
      End
      Begin VB.Label Label40 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Consider Basic as Monthly"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   615
         Left            =   5400
         TabIndex        =   108
         Top             =   1920
         Width           =   1815
      End
      Begin VB.Label Label32 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Category"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   104
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label61 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Week Holiday1"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5400
         TabIndex        =   98
         Top             =   480
         Width           =   1575
      End
      Begin VB.Label Label62 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Week Holiday2"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5400
         TabIndex        =   97
         Top             =   915
         Width           =   1575
      End
      Begin VB.Label Label44 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Shift"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   90
         Top             =   7080
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Shape Shape6 
         Height          =   2655
         Left            =   10560
         Top             =   0
         Width           =   15
      End
      Begin VB.Shape Shape5 
         Height          =   2655
         Left            =   5160
         Top             =   0
         Width           =   15
      End
      Begin VB.Label Label63 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Employee Type"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5400
         TabIndex        =   36
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label57 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Grade"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   135
         TabIndex        =   35
         Top             =   2235
         Width           =   1575
      End
      Begin VB.Label Label56 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Designation (Current)"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   135
         TabIndex        =   34
         Top             =   1800
         Width           =   1935
      End
      Begin VB.Label Label55 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Designation (Joined)"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   135
         TabIndex        =   33
         Top             =   1395
         Width           =   1695
      End
      Begin VB.Label Label54 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Department"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   135
         TabIndex        =   32
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label Label53 
         BackStyle       =   0  'Transparent
         Caption         =   "Official Info :-"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   135
         TabIndex        =   31
         Top             =   120
         Width           =   2055
      End
      Begin VB.Line Line2 
         X1              =   -120
         X2              =   14880
         Y1              =   2640
         Y2              =   2640
      End
   End
   Begin VB.Label Label72 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Requisation"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   495
      Left            =   6000
      TabIndex        =   216
      Top             =   600
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Label LblEmpid 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Empid"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   13800
      TabIndex        =   79
      Top             =   600
      Width           =   1095
   End
End
Attribute VB_Name = "FrmEmployee"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public gBranch As String
Dim strStream As ADODB.Stream

Private Sub calBirth_DateClick(ByVal DateClicked As Date)
    txtBirthDate.Text = Format(calBirth.Value, "DD/MM/yyyy")
    calBirth.Visible = False

End Sub

Private Sub CalFBirth_DateClick(ByVal DateClicked As Date)
    txtFBirthDt.Text = Format(CalFBirth.Value, "DD/MM/yyyy")
    CalFBirth.Visible = False
End Sub

Private Sub CalFromDateExp_DateClick(ByVal DateClicked As Date)
    txtFromDtExp.Text = Format(CalFromDateExp.Value, "DD/MM/yyyy")
    CalFromDateExp.Visible = False
End Sub

Private Sub CalIncriment_DateClick(ByVal DateClicked As Date)
    txtIncDate.Text = Format(CalIncriment.Value, "DD/MM/yyyy")
    CalIncriment.Visible = False
End Sub

Private Sub CalJoin_DateClick(ByVal DateClicked As Date)
     txtJoinDate.Text = Format(CalJoin.Value, "DD/MM/yyyy")
    CalJoin.Visible = False
End Sub

Private Sub CalLeave_DateClick(ByVal DateClicked As Date)
     txtLeaveDate.Text = Format(CalLeave.Value, "DD/MM/yyyy")
     CalLeave.Visible = False

End Sub

Private Sub CalPass_DateClick(ByVal DateClicked As Date)
    txtQPassDate.Text = Format(CalPass.Value, "DD/MM/yyyy")
    CalPass.Visible = False
End Sub

Private Sub CalRetire_DateClick(ByVal DateClicked As Date)
    txtRetireDate.Text = Format(CalRetire.Value, "DD/MM/yyyy")
    CalRetire.Visible = False
     
End Sub

Private Sub CalTodateExp_DateClick(ByVal DateClicked As Date)
        txtTodtExp.Text = Format(CalTodateExp.Value, "DD/MM/yyyy")
        CalTodateExp.Visible = False
End Sub

Private Sub Check1_Click()

End Sub

Private Sub Check3_Click()

End Sub

Private Sub ChkESIC_Click()
    If ChkESIC.Value = 1 Then
        lblESICNO.Visible = True
        txtESICNo.Visible = True
    Else
        lblESICNO.Visible = False
        txtESICNo.Visible = False
    End If
End Sub

Private Sub chkFPF_Click()
    If chkFPF.Value = 1 Then
        lblFPFNO.Visible = True
        txtfpfno.Visible = True
    Else
        lblFPFNO.Visible = False
        txtfpfno.Visible = False
    End If
End Sub

Private Sub ChkLWF_Click()
    If ChkLWF.Value = 1 Then
        lblLWFNO.Visible = True
        txtLWFNo.Visible = True
    Else
        lblLWFNO.Visible = False
        txtLWFNo.Visible = False
    End If
End Sub

Private Sub chkPf_Click()
    If chkPf.Value = 1 Then
        lblPf.Visible = True
        txtPFNO.Visible = True
    Else
        lblPf.Visible = False
        txtPFNO.Visible = False
    End If
End Sub

Private Sub chkPtno_Click()
    If chkPtno.Value = 1 Then
        lblPTNO.Visible = True
        txtPTNo.Visible = True
    Else
        lblPTNO.Visible = False
        txtPTNo.Visible = False
    End If
End Sub

Private Sub chkTDS_Click()
    If chkTDS.Value = 1 Then
        lblPanno.Visible = True
        txtPANNO.Visible = True
    Else
        lblPanno.Visible = False
        txtPANNO.Visible = False
    End If
End Sub

Private Sub CmbPaymentmode_Change()
    If CmbPaymentmode.Text <> "Cash" Then
        txtAccNo.Visible = True
        txtBankName.Visible = True
    Else
        txtAccNo.Visible = False
        txtBankName.Visible = False
    End If
End Sub

Private Sub cmdAdd_Click()
    cmdAdd.Enabled = False
    CmbPrefix.Enabled = True
    CmbPrefix.SetFocus
    cmdSave.Enabled = True
    PicBasic.Enabled = True
    PicDed.Enabled = True
    PicPersonal.Enabled = True
    PicAddon.Enabled = True
    txtFname.Enabled = True
    txtCompId.Enabled = True
    CmbPrefix.Enabled = True
    CmdFind.Enabled = False
    lblMode.Caption = "Add Mode"
    txtAccNo.Text = ""
    txtBankName.Text = ""
    txtBasic.Text = ""
    txtBirthDate.Text = ""
    txtCompId.Text = ""
    CmbWH1.Text = "(none)"
    CmbWh2.Text = "(none)"
    OptLocal.Value = True
    
    XButton2.Enabled = True
    
   ' txtDocExpDt.Text = ""
'    txtDocIssueDt.Text = ""
'    txtdocNo.Text = ""
'    txtDRemark.Text = ""
    'txtECompName.Text = ""
    txtEmail.Text = ""
    'TxtExpDesi.Text = ""
    'txtExpFromDt.Text = ""
    'txtExpPerson.Text = ""
    'txtexpReason.Text = ""
    'txtExpSalary.Text = ""
    'txtExpTodt.Text = ""
    txtFamilyName.Text = ""
    txtFBirthDt.Text = ""
    txtFname.Text = ""
    TxtfOccupation.Text = ""
    txtIncDate.Text = ""
    txtJoinDate.Text = ""
    TxtLAdrl1.Text = "": TxtLAdrl2.Text = "": TxtLAdrl3.Text = ""
    TxtNAdrl1.Text = "": TxtNAdrl2.Text = "": TxtNAdrl3.Text = ""
    txtLeaveDate.Text = ""
    TxtLFaxNO.Text = ""
    txtLocalTelNo.Text = ""
    txtLPin.Text = ""
'    TxtMobile.Text = ""
    txtNFaxNo.Text = ""
    txtNPin.Text = ""
    TxtNTelNo.Text = ""
'    TxtPBirth.Text = ""
    'txtQDegree.Text = ""
    txtRetireDate.Text = ""


'    GridDocument.Clear: GridDocument.Rows = 2: GridDocument.FormatString = "|Document No.     |   Issue Date         |     Expiry Date      |       Remarks            "
    GridFamily.Clear: GridFamily.Rows = 2: GridFamily.FormatString = "|  Relation                    |   Name Of Family Member    |    Occupation        |  Date of Birth     |    Country "
    
    
    
    
    'ComboDataSelect CmbCBirth, "":
    ComboDataSelect CmbDepartment, ""
     'ComboDataSelect CmbExpCity, ""
    ComboDataSelect CmbFBirthCountry, "": 'ComboDataSelect CmbExpCountry, ""
    ComboDataSelect CmbGrade, "": cmblCity.Text = ""
    CmbLState = "": ComboDataSelect CmbLCountry, ""
   ' ComboDataSelect CmbNationality, "": ComboDataSelect CmbPrevNationality, ""
    cmbNcity = "": ComboDataSelect CmbNCountry, ""
    CmbNState = "": ComboDataSelect CmbPaymentmode, ""
    ComboDataSelect CmbPostJoin, "": ComboDataSelect CmbPost, ""
    ComboDataSelect CmbPrefix, "": 'ComboDataSelect CmbQCity, ""
     ComboDataSelect CmbRelation, ""
    ComboDataSelect CmbReligion, "": ComboDataSelect CmbSalType, ""
    
    
    lblEmpID.Caption = FindValue("Select Isnull(Max(Empid),0) From Employee Where Branch ='" + gBranch + "'")
    If lblEmpID.Caption = "" Then lblEmpID.Caption = "100001"
    If (Val(lblEmpID.Caption) + 1) > 99999 And (Val(lblEmpID.Caption) + 1) < 1000000 Then lblEmpID.Caption = Trim(Str(Val(lblEmpID.Caption) + 1))
    If (Val(lblEmpID.Caption) + 1) > 9999 And (Val(lblEmpID.Caption) + 1) < 100000 Then lblEmpID.Caption = "1" + Trim(Str(Val(lblEmpID.Caption) + 1))
    If (Val(lblEmpID.Caption) + 1) > 999 And (Val(lblEmpID.Caption) + 1) < 10000 Then lblEmpID.Caption = "10" + Trim(Str(Val(lblEmpID.Caption) + 1))
    If (Val(lblEmpID.Caption) + 1) > 99 And (Val(lblEmpID.Caption) + 1) < 1000 Then lblEmpID.Caption = "100" + Trim(Str(Val(lblEmpID.Caption) + 1))
    If (Val(lblEmpID.Caption) + 1) > 9 And (Val(lblEmpID.Caption) + 1) < 100 Then lblEmpID.Caption = "1000" + Trim(Str(Val(lblEmpID.Caption) + 1))
    If (Val(lblEmpID.Caption) + 1) < 10 Then lblEmpID.Caption = "10000" + Trim(Str(Val(lblEmpID.Caption) + 1))
End Sub

Private Sub CmdBasic_Click()
    If PicBasic.Visible = True Then
        PicBasic.Visible = False
        CmdBasic.BackColor = &HC0C0C0
    Else
        PicBasic.Visible = True
        PicPersonal.Visible = False
        'PicFamily.Visible = False
        'CmdFamily.BackColor = &H00FFD1AD&
        CmdBasic.BackColor = &H8080FF
        CmdGen.BackColor = &HC0C0C0
        PicAddon.Visible = False
        CmdQualification.BackColor = &HC0C0C0
        PicDed.Visible = False
        CmdDeduction.BackColor = &HC0C0C0
        'If PicBasic.Enabled = True Then CmbDepartment.SetFocus
    End If
End Sub

Private Sub cmdCancel_Click()
    cmdAdd.Enabled = True
    cmdDelete.Enabled = True
    
End Sub

Private Sub cmdChange_Click()
    cmdSave.Enabled = True
    lblMode.Caption = "Edit Mode"
    PicBasic.Enabled = True
    PicDed.Enabled = True
    PicPersonal.Enabled = True
    PicAddon.Enabled = True
    txtFname.Enabled = True
    txtCompId.Enabled = True
    CmbPrefix.Enabled = True
    cmdAdd.Enabled = False
    cmdDelete.Enabled = False
    XButton2.Enabled = False
    'lblMode.Caption = "Add Mode"
End Sub

Private Sub cmdClose_Click()
     Unload FrmEmployee
     'FrmMain.Toolbar1.Visible = True
End Sub

Private Sub cmdExit_Click()
    Unload FrmEmployee
End Sub

Private Sub CmdFamily_Click()
    If PicFamily.Visible = True Then
        PicFamily.Visible = False
        CmdFamily.BackColor = &HC0C0C0
    Else
        PicFamily.Visible = True
        PicBasic.Visible = False
        CmdGen.BackColor = &HC0C0C0
        CmdBasic.BackColor = &HC0C0C0
        CmdFamily.BackColor = &H8080FF
        PicPersonal.Visible = False
        PicQualification.Visible = False
        CmdQualification.BackColor = &HC0C0C0
    End If
End Sub

Private Sub CmdDEdit_Click()
    Dim mRow As Integer
    mRow = GridDocument.RowSel
    txtdocNo.Text = GridDocument.TextMatrix(mRow, 1)
    txtDocIssueDt.Text = GridDocument.TextMatrix(mRow, 2)
    txtDocExpDt.Text = GridDocument.TextMatrix(mRow, 3)
    txtDRemark.Text = GridDocument.TextMatrix(mRow, 4)
End Sub

Private Sub CmdDeduction_Click()
    If PicDed.Visible = True Then
        PicDed.Visible = False
        CmdDeduction.BackColor = &HC0C0C0
    Else
        PicDed.Visible = True
        PicAddon.Visible = False
        PicBasic.Visible = False
        PicPersonal.Visible = False
        CmdBasic.BackColor = &HC0C0C0
        CmdDeduction.BackColor = &H8080FF
        CmdQualification.BackColor = &HC0C0C0
        CmdGen.BackColor = &HC0C0C0
    End If
End Sub

Private Sub cmdDelete_Click()
    lblMode.Caption = "Delete Mode"
    
    If FindValue("Select isnull(Empid,'') from Monthly Where Empid = '" + gBranch + "' and Empid= '" + lblEmpID.Caption + "'") = "" Then
        If MsgBox("Are you sure want to Delete ?", vbYesNo) = vbYes Then
            If txtFname.Text <> "" Then
                Xmain.gsDbDbf.Execute "Delete From Employee Where Branch = '" + gBranch + "' And EmpId = '" + lblEmpID.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From AddonMas Where Branch = '" + gBranch + "' And Code = '" + lblEmpID.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From EmpFamily Where Branch = '" + gBranch + "' And EmpCode = '" + lblEmpID.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From EmpAddress Where Branch = '" + gBranch + "' And EmpId = '" + lblEmpID.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From EmpImage Where Branch = '" + gBranch + "' And EmpId = '" + lblEmpID.Caption + "'"
            Else
                MsgBox "Nothing to Delete"
            End If
        End If
        BlankData
    End If
End Sub

Private Sub CmdDInsert_Click()
    If GridDocument.Rows = 1 Then GridDocument.Rows = 2
    If GridDocument.Rows >= 2 And GridDocument.TextMatrix(1, 1) <> "" Then GridDocument.Rows = GridDocument.Rows + 1
    Dim i As Integer
    i = GridDocument.Rows
    GridDocument.Cols = 6
    GridDocument.TextMatrix(i - 1, 1) = txtdocNo.Text
    GridDocument.TextMatrix(i - 1, 2) = txtDocIssueDt.Text
    GridDocument.TextMatrix(i - 1, 3) = txtDocExpDt.Text
    GridDocument.TextMatrix(i - 1, 4) = txtDRemark.Text
    GridDocument.TextMatrix(i - 1, 5) = txtDocRemind.Text
    txtdocNo.Text = "": txtDocIssueDt.Text = "": txtDocExpDt.Text = "": txtDRemark.Text = "": txtDocRemind.Text = ""
End Sub

Private Sub CmdDRemove_Click()
    Dim mRow As Integer
    mRow = GridDocument.RowSel
    If mRow = 1 Then
        GridDocument.TextMatrix(mRow, 1) = ""
        GridDocument.TextMatrix(mRow, 2) = ""
        GridDocument.TextMatrix(mRow, 3) = ""
        GridDocument.TextMatrix(mRow, 4) = ""
    Else
        GridDocument.RemoveItem mRow
    End If
End Sub

Private Sub CmdEEdit_Click()
    Dim mRow As Integer
    mRow = GridExp.RowSel
    txtECompName.Text = GridExp.TextMatrix(mRow, 1)
    TxtExpDesi.Text = GridExp.TextMatrix(mRow, 2)
    txtExpFromDt.Text = GridExp.TextMatrix(mRow, 3)
    txtExpTodt.Text = GridExp.TextMatrix(mRow, 4)
    txtExpSalary.Text = GridExp.TextMatrix(mRow, 5)
    txtExpPerson.Text = GridExp.TextMatrix(mRow, 6)
    txtexpReason.Text = GridExp.TextMatrix(mRow, 7)
    CmbExpCountry.Text = GridExp.TextMatrix(mRow, 8)
    CmbExpCity.Text = GridExp.TextMatrix(mRow, 9)
End Sub

Private Sub CmdEInsert_Click()
    If GridExp.Rows > 2 Then GridExp.Rows = GridExp.Rows + 1
    Dim i As Integer
    i = GridExp.Rows
    GridExp.Cols = 10
    GridExp.TextMatrix(i - 1, 1) = txtECompName.Text
    GridExp.TextMatrix(i - 1, 2) = TxtExpDesi.Text
    GridExp.TextMatrix(i - 1, 3) = txtExpFromDt.Text
    GridExp.TextMatrix(i - 1, 4) = txtExpTodt.Text
    GridExp.TextMatrix(i - 1, 5) = txtExpSalary.Text
    GridExp.TextMatrix(i - 1, 6) = txtExpPerson.Text
    GridExp.TextMatrix(i - 1, 7) = txtexpReason.Text
    GridExp.TextMatrix(i - 1, 8) = CmbExpCountry.Text
    GridExp.TextMatrix(i - 1, 9) = CmbExpCity.Text
    
    txtECompName.Text = "": TxtExpDesi.Text = "": txtExpFromDt.Text = ""
    txtExpTodt.Text = "": txtExpSalary.Text = "": txtExpPerson.Text = ""
    txtexpReason.Text = ""
    'ComboDataSelect CmbExpCountry, ""
    'ComboDataSelect CmbExpCity, ""
        
End Sub

Private Sub CmdERemove_Click()
    Dim mRow As Integer
    mRow = GridExp.RowSel
    If mRow = 1 Then
        GridExp.TextMatrix(mRow, 1) = ""
        GridExp.TextMatrix(mRow, 2) = ""
        GridExp.TextMatrix(mRow, 3) = ""
        GridExp.TextMatrix(mRow, 4) = ""
        GridExp.TextMatrix(mRow, 5) = ""
        GridExp.TextMatrix(mRow, 6) = ""
        GridExp.TextMatrix(mRow, 7) = ""
        GridExp.TextMatrix(mRow, 8) = ""
        GridExp.TextMatrix(mRow, 9) = ""
    Else
        GridExp.RemoveItem mRow
    End If
End Sub

Private Sub CmdFAdd_Click()
    If GridFamily.Rows >= 2 And GridFamily.TextMatrix(1, 1) <> "" Then GridFamily.Rows = GridFamily.Rows + 1
    Dim i As Integer
    i = GridFamily.Rows
    GridFamily.Cols = 6
    GridFamily.TextMatrix(i - 1, 1) = CmbRelation.Text
    GridFamily.TextMatrix(i - 1, 2) = txtFamilyName.Text
    GridFamily.TextMatrix(i - 1, 3) = TxtfOccupation.Text
    GridFamily.TextMatrix(i - 1, 4) = txtFBirthDt.Text
    GridFamily.TextMatrix(i - 1, 5) = CmbFBirthCountry.Text
    
    ComboDataSelect CmbRelation, "": txtFamilyName.Text = "": TxtfOccupation.Text = "": txtFBirthDt.Text = ""
    ComboDataSelect CmbFBirthCountry, ""
End Sub

Private Sub CmdFDel_Click()
    Dim mRow As Integer
    mRow = GridFamily.RowSel
    If mRow = 1 Then
        GridFamily.TextMatrix(mRow, 1) = ""
        GridFamily.TextMatrix(mRow, 2) = ""
        GridFamily.TextMatrix(mRow, 3) = ""
        GridFamily.TextMatrix(mRow, 4) = ""
        GridFamily.TextMatrix(mRow, 5) = ""
        'GridFamily.TextMatrix(mRow, 6) = ""
    Else
        GridFamily.RemoveItem mRow
    End If

End Sub

Private Sub CmdFEdit_Click()
    Dim mRow As Integer
    mRow = GridFamily.RowSel
    CmbRelation.Text = GridFamily.TextMatrix(mRow, 1)
    txtFamilyName.Text = GridFamily.TextMatrix(mRow, 2)
    TxtfOccupation.Text = GridFamily.TextMatrix(mRow, 3)
    txtFBirthDt.Text = GridFamily.TextMatrix(mRow, 4)
    CmbFBirthCountry.Text = GridFamily.TextMatrix(mRow, 5)
End Sub

Private Sub CmdFind_Click()
    With FrmFindEmp
        '.Tag = "Sales"
        .Show vbModal
        If .Tag <> "" Then
            Dim mRecordSet As New ADODB.Recordset, mStr As String
            mStr = "Select  Employee.empid as id,* From Employee Left outer Join AddonMas on Employee.Empid = AddonMas.Empid " _
                  & " Where Employee.Branch = '" + gBranch + "' And Employee.Empid ='" + FrmFindEmp.mCode + "'"
                
            mRecordSet.Open mStr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                
            If mRecordSet.EOF <> True Then
                    txtEName.Text = mRecordSet!Ename
                    txtFname.Text = mRecordSet!Efname
                    txtSname.Text = mRecordSet!Esname
                    txtCompId.Text = mRecordSet!EmpCompId
                    txtAccNo.Text = mRecordSet!AccNo
                    cmbBlood.Text = mRecordSet!Bloodgroup
                                       
                    txtTDSAmt.Text = mRecordSet!TDSAmt
                    txtMaxLoanAmt.Text = mRecordSet!MaxLoan
                    txtTotLoanAmt.Text = mRecordSet!TotLoan
                    txtPermit.Text = mRecordSet!Permitno
                    txtPermitIssueDt.Text = mRecordSet!PermitIssudt
                    txtPermitExpDt.Text = mRecordSet!PermitExpidt
                    
                     txtContract.Text = mRecordSet!Contno
                    txtContractIssueDt.Text = mRecordSet!ContIssudt
                      txtContractexpdt.Text = mRecordSet!ContExpidt
                    
                    txtVisa.Text = mRecordSet!Visano
                    txtVisaIssueDt.Text = mRecordSet!VisaIssudt
                     txtVisaexpDt.Text = mRecordSet!VisaExpidt
                    
                    txtVisa.Text = mRecordSet!Passportno
                     txtPassportIssueDt.Text = mRecordSet!PassportIssudt
                     txtPassportExpDt.Text = mRecordSet!PassportExpidt
                    txtCitizen.Text = mRecordSet!Citizenid
                    
                    
                   'txtPdays.Text = mRecordSet!SumPresent
                    If IsNull(mRecordSet!bkcode) = True Then
                        txtBankName.Text = ""
                    Else
                        txtBankName.Text = FindValue("Select name from Master Where code = '" + mRecordSet!bkcode + "'")
                    End If
                   ' If mRecordSet!Type = 1 Then
                        OptLocal.Value = True
                    'Else
                     '   OptLocal.Value = False
                     '   OptForeign.Value = True
                    'End If
                    
                    CmbPrefix.ListIndex = mRecordSet!Prefix
                    lblEmpID.Caption = IIf(IsNull(mRecordSet!Empid) = True, "", mRecordSet!Empid)
                    txtBasic.Text = mRecordSet!Basic
                    
                    ComboDataSelect CmbWH1, IIf(IsNull(mRecordSet!wkHoli1) = True, "", mRecordSet!wkHoli1)
                    ComboDataSelect CmbWh2, IIf(IsNull(mRecordSet!wkHoli2) = True, "", mRecordSet!wkHoli2)
                    
                    
                    If IsNull(mRecordSet!ID) = False Then
                        TxtLAdrl1.Text = mRecordSet!Add1
                        TxtLAdrl2.Text = mRecordSet!Add2
                        TxtLAdrl3.Text = mRecordSet!Add3
                        TxtNAdrl1.Text = mRecordSet!nAdd1
                        TxtNAdrl2.Text = mRecordSet!nAdd2
                        TxtNAdrl3.Text = mRecordSet!nAdd3
                        txtLPin.Text = mRecordSet!Pin
                        txtNPin.Text = mRecordSet!nPin
                        txtLocalTelNo.Text = mRecordSet!Tel1
                        TxtNTelNo.Text = mRecordSet!NTel1
                        TxtLFaxNO.Text = mRecordSet!Fax1
                        txtNFaxNo.Text = mRecordSet!NFax1
                    End If
                    
                    CmbSalType.ListIndex = mRecordSet!Emptype
                    CmbPaymentmode.ListIndex = mRecordSet!PayMode
                    
                    
                    If mRecordSet!pfappl = 1 Then
                        chkPf.Value = 1
                        txtPFNO.Text = mRecordSet!PFNO
                    End If
                    If mRecordSet!tdsappl = 1 Then
                        chkTDS.Value = 1
                        txtPANNO.Text = mRecordSet!Pan
                    End If
                    If mRecordSet!FPFAppl = 1 Then
                        chkFPF.Value = 1
                        txtfpfno.Text = mRecordSet!FPFNo
                    End If
                    If mRecordSet!ESICappl = 1 Then
                        ChkESIC.Value = 1
                        txtESICNo.Text = mRecordSet!EsicNo
                    End If
                    If mRecordSet!ProfAppl = 1 Then
                        chkPtno.Value = 1
                        txtPTNo.Text = mRecordSet!PTNo
                    End If
                    If mRecordSet!LWFappl = 1 Then
                        ChkLWF.Value = 1
                        txtLWFNo.Text = mRecordSet!LWFNo
                    End If
                    
                    If IsNull(mRecordSet!ID) = False Then
                        ComboDataSelect CmbReligion, FindValue("Select Religion From Religion Where Branch = '" + gBranch + "' And ReligionNo ='" + mRecordSet!ReligionNo + "'")
                        txtLocalTelNo.Text = mRecordSet!Tel1
                    End If
                    If IsNull(mRecordSet!Email) = True Then
                        txtEmail.Text = ""
                    Else
                        txtEmail.Text = mRecordSet!Email
                    End If
                    If mRecordSet!Sex = "M" Then
                        OptMale.Value = True
                    Else
                        OptFemale.Value = True
                    End If
                    If mRecordSet!Married = True Then
                        OptMarriedYes.Value = True
                    Else
                        OptMarriedNo.Value = True
                    End If
                    If mRecordSet!Status = "W" Then
                        OptWorking.Value = True
                    Else
                        OptLeft.Value = True
                    End If
                    
                    txtJoinDate.Text = IIf(mRecordSet!DOJ = "1900-01-01 00:00:00.000", "", mRecordSet!DOJ)
                    txtLeaveDate.Text = IIf(mRecordSet!DOL = "1900-01-01 00:00:00.000", "", mRecordSet!DOL)
                    txtIncDate.Text = IIf(mRecordSet!DOI = "1900-01-01 00:00:00.000", "", mRecordSet!DOI)
                    txtBirthDate.Text = IIf(mRecordSet!DOB = "1900-01-01 00:00:00.000", "", mRecordSet!DOB)
                    txtRetireDate.Text = IIf(mRecordSet!DOR = "1900-01-01 00:00:00.000", "", mRecordSet!DOR)
                    txtReviewDate.Text = IIf(mRecordSet!DORV = "1900-01-01 00:00:00.000", "", mRecordSet!DORV)
                    
                    If IsNull(mRecordSet!ID) = False Then
                        cmblCity.Text = mRecordSet!City
                        cmbNcity.Text = mRecordSet!nCity
                        CmbLState.Text = mRecordSet!State
                        CmbNState.Text = mRecordSet!nState
                        ComboDataSelect CmbLCountry, "India"
                        ComboDataSelect CmbNCountry, "India"
                    End If
                    
                    ComboDataSelect CmbPost, FindValue("Select Post From Post Where Post.PostNo = '" + mRecordSet!Postno + "' And Post.Branch = '" + gBranch + "' ")
                    ComboDataSelect CmbPostJoin, FindValue("Select Post From Post Where Post.PostNO = '" + mRecordSet!PostNoJoin + "' And Post.Branch = '" + gBranch + "' ")
                    ComboDataSelect CmbDepartment, FindValue("Select Dept From Dept Where Dept.DeptNO = '" + mRecordSet!DeptNo + "' And Dept.Branch = '" + gBranch + "' ")
                    ComboDataSelect CmbGrade, FindValue("Select Grade From Grade Where Grade.Gradeno = '" + mRecordSet!Gradeno + "' And Grade.Branch = '" + gBranch + "' ")
                    ComboDataSelect CmbCategory, FindValue("Select Category From Empcategory Where catno = '" + mRecordSet!cateno + "' And Branch = '" + gBranch + "' ")
                    
                    '!cateno = FindValue("Select catno From EmpCategory Where Branch ='" + gBranch + "' And Category ='" + CmbCategory.Text + "'")
        
                    
'                    Dim n As Integer
'                    Dim rs As New ADODB.Recordset
'                    rs.Open "Select * From Documents Where Branch = '" + gBranch + "' And EMpid = '" + mRecordSet!ID + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
'                    GridDocument.Rows = 2
'                    If rs.EOF <> True Then
'                        n = 1
'                        Do While rs.EOF <> True
'                            GridDocument.TextMatrix(n, 1) = rs!DocNo
'                            GridDocument.TextMatrix(n, 2) = rs!Issuedate
'                            GridDocument.TextMatrix(n, 3) = rs!ExpDate
'                            GridDocument.TextMatrix(n, 4) = rs!DocType
'                            GridDocument.TextMatrix(n, 5) = Val(rs!Days)
'
'                            n = n + 1
'                            GridDocument.Rows = GridDocument.Rows + 1
'                            rs.MoveNext
'                        Loop
'                    End If
'                    rs.Close
'                    GridDocument.Rows = GridDocument.Rows - 1
                    Dim rs As New ADODB.Recordset
                   
                   Dim rsAddon As New ADODB.Recordset
                    With rsAddon
                        .Open "select * from AddonMas where Empid = '" + mRecordSet!ID + "' ", Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
                        If .EOF = False Then
                            Dim i As Integer
                            For i = Grid.FixedRows To Grid.Rows - 1
                                Grid.TextMatrix(i, 3) = IIf(IsNull(.Fields(Grid.TextMatrix(i, 1))) = True, "", .Fields(Grid.TextMatrix(i, 1)))
                            Next
                        End If
                        .Close
                    End With
                    GridLeave.Rows = 2
                    Dim X As Integer
                    X = 1
                    With rsAddon
                        .Open "Select * from EmployeeLeave where Branch='" + gBranch + "' and Empid = '" + mRecordSet!ID + "' and fromdate is not null Order by FromDate", Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
                        If .EOF = False Then
                                Do While .EOF <> True
                                    If GridLeave.Rows = 2 And GridLeave.TextMatrix(1, 1) = "" Then
                                        GridLeave.TextMatrix(1, 0) = FindValue("Select Leave From Leave Where Shortt = '" + .Fields("Leave") + "'")
                                        GridLeave.TextMatrix(1, 1) = .Fields("Leave")
                                        GridLeave.TextMatrix(1, 2) = .Fields("Branch")
                                        GridLeave.TextMatrix(1, 3) = IIf(IsNull(.Fields("FromDate")) = True, "", .Fields("FromDate"))
                                        GridLeave.TextMatrix(1, 4) = IIf(IsNull(.Fields("toDate")) = True, "", .Fields("toDate"))
                                        GridLeave.TextMatrix(1, 5) = .Fields("Total")
                                        GridLeave.TextMatrix(1, 6) = .Fields("Balance")
                                        GridLeave.TextMatrix(1, 10) = .Fields("Rate")
                                        If IsNull(.Fields("Remaining")) = True Or IIf(IsNull(.Fields("Remaining")) = True, 0, .Fields("Remaining")) = "0" Then
                                            GridLeave.Row = 1
                                            GridLeave.Col = 7
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = 1
                                            GridLeave.Col = 8
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = 1
                                            GridLeave.Col = 9
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                       ElseIf IsNull(.Fields("Remaining")) = False And IIf(IsNull(.Fields("Remaining")) = True, 0, .Fields("Remaining")) = "1" Then
                                            GridLeave.Row = 1
                                            GridLeave.Col = 7
                                            Set GridLeave.CellPicture = Piccheck.Picture
                                            GridLeave.Row = 1
                                            GridLeave.Col = 8
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = 1
                                            GridLeave.Col = 9
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                       ElseIf IsNull(.Fields("Remaining")) = False And IIf(IsNull(.Fields("Remaining")) = True, 0, .Fields("Remaining")) = "2" Then
                                            GridLeave.Row = 1
                                            GridLeave.Col = 7
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = 1
                                            GridLeave.Col = 8
                                            Set GridLeave.CellPicture = Piccheck.Picture
                                            GridLeave.Row = 1
                                            GridLeave.Col = 9
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                       ElseIf IsNull(.Fields("Remaining")) = False And IIf(IsNull(.Fields("Remaining")) = True, 0, .Fields("Remaining")) = "3" Then
                                            GridLeave.Row = 1
                                            GridLeave.Col = 7
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = 1
                                            GridLeave.Col = 8
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = 1
                                            GridLeave.Col = 9
                                            Set GridLeave.CellPicture = Piccheck.Picture
                                       End If
                                       GridLeave.ColAlignment(7) = flexAlignLeftCenter
                                       GridLeave.ColAlignment(8) = flexAlignLeftCenter
                                       GridLeave.ColAlignment(9) = flexAlignLeftCenter
                                    Else
                                        GridLeave.TextMatrix(X, 0) = FindValue("Select Leave From Leave Where Shortt = '" + .Fields("Leave") + "'")
                                        GridLeave.TextMatrix(X, 1) = .Fields("Leave")
                                        GridLeave.TextMatrix(X, 2) = .Fields("Branch")
                                        GridLeave.TextMatrix(X, 3) = .Fields("FromDate")
                                        GridLeave.TextMatrix(X, 4) = .Fields("ToDate")
                                        GridLeave.TextMatrix(X, 5) = .Fields("Total")
                                        GridLeave.TextMatrix(X, 6) = .Fields("Balance")
                                        GridLeave.TextMatrix(X, 10) = .Fields("Rate")
                                        If IsNull(.Fields("Remaining")) = True Or IIf(IsNull(.Fields("Remaining")) = True, 0, .Fields("Remaining")) = "0" Then
                                            GridLeave.Row = X
                                            GridLeave.Col = 7
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = X
                                            GridLeave.Col = 8
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = X
                                            GridLeave.Col = 9
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                       ElseIf IsNull(.Fields("Remaining")) = False And IIf(IsNull(.Fields("Remaining")) = True, 0, .Fields("Remaining")) = "1" Then
                                            GridLeave.Row = X
                                            GridLeave.Col = 7
                                            Set GridLeave.CellPicture = Piccheck.Picture
                                            GridLeave.Row = X
                                            GridLeave.Col = 8
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = X
                                            GridLeave.Col = 9
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                       ElseIf IsNull(.Fields("Remaining")) = False And IIf(IsNull(.Fields("Remaining")) = True, 0, .Fields("Remaining")) = "2" Then
                                            GridLeave.Row = X
                                            GridLeave.Col = 7
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = X
                                            GridLeave.Col = 8
                                            Set GridLeave.CellPicture = Piccheck.Picture
                                            GridLeave.Row = X
                                            GridLeave.Col = 9
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                       ElseIf IsNull(.Fields("Remaining")) = False And IIf(IsNull(.Fields("Remaining")) = True, 0, .Fields("Remaining")) = "3" Then
                                            GridLeave.Row = X
                                            GridLeave.Col = 7
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = X
                                            GridLeave.Col = 8
                                            Set GridLeave.CellPicture = Picuncheck.Picture
                                            GridLeave.Row = X
                                            GridLeave.Col = 9
                                            Set GridLeave.CellPicture = Piccheck.Picture
                                       End If
                                       GridLeave.ColAlignment(7) = flexAlignLeftCenter
                                       GridLeave.ColAlignment(8) = flexAlignLeftCenter
                                       GridLeave.ColAlignment(9) = flexAlignLeftCenter
                                    End If
                                    X = X + 1
                                    GridLeave.Rows = GridLeave.Rows + 1
                                .MoveNext
                                Loop
                        End If
                        .Close
                        If GridLeave.Rows > 2 Then
                            GridLeave.Rows = GridLeave.Rows - 1
                        End If
                    End With
                    
                    
                    
                   
                    GridFamily.Rows = 2
                    rs.Open "Select * From EmpFamily Where Branch = '" + gBranch + "' And EmpCode = '" + mRecordSet!ID + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                    If rs.EOF <> True Then
                        n = 1
                        Do While rs.EOF <> True
                            GridFamily.TextMatrix(n, 1) = rs!Relation
                            GridFamily.TextMatrix(n, 2) = rs!FlyMemName
                            GridFamily.TextMatrix(n, 3) = rs!FlyMemOcup
                            GridFamily.TextMatrix(n, 4) = rs!FlyMemDOB
                            GridFamily.TextMatrix(n, 5) = rs!FlyMemEmpAdd
                            n = n + 1
                            GridFamily.Rows = GridFamily.Rows + 1
                            rs.MoveNext
                        Loop
                    End If
                    rs.Close
            End If
            mRecordSet.Close
        End If
    End With
    Dim rsEmp As New ADODB.Recordset
    OpenRsView rsEmp, "EmpImage", "Branch ='" + gBranch + "' And empid ='" + lblEmpID.Caption + "'", "ImageName"
    If Not LoadPictureFromDB(rsEmp) Then
        'MsgBox "Invalid Data Or No Picture In DB"
         Image1.Picture = Nothing
    End If
    rsEmp.Close
    cmdChange.Enabled = True
    Unload FrmFindEmp
End Sub

Private Sub CmdGen_Click()
    If PicPersonal.Visible = True Then
        PicPersonal.Visible = False
        CmdGen.BackColor = &HC0C0C0
    Else
        PicPersonal.Visible = True
        PicBasic.Visible = False
        'PicFamily.Visible = False
        CmdGen.BackColor = &H8080FF
        CmdBasic.BackColor = &HC0C0C0
        'CmdFamily.BackColor = &H00FFD1AD&
        PicAddon.Visible = False
        CmdQualification.BackColor = &HC0C0C0
           PicDed.Visible = False
        CmdDeduction.BackColor = &HC0C0C0
    End If
End Sub

Private Sub CmdLEdit_Click()
    Dim mRow As Integer
    mRow = GridLeave.RowSel
    CmbLeave.Text = GridLeave.TextMatrix(mRow, 1)
    txtLFromDate.Text = GridLeave.TextMatrix(mRow, 2)
    TxtLtoDate.Text = GridLeave.TextMatrix(mRow, 3)
    TxtLTot.Text = GridLeave.TextMatrix(mRow, 4)
    TxtLBal.Text = GridLeave.TextMatrix(mRow, 5)
    If GridLeave.TextMatrix(mRow, 6) = "EnCash" Then
        ChkEnCash.Value = 1
    ElseIf GridLeave.TextMatrix(mRow, 6) = "Carry" Then
        ChkCarry.Value = 1
    Else
        ChkLoss.Value = 1
    End If
End Sub


Private Sub CmdLRemove_Click()
    Dim mRow As Integer
    mRow = GridLeave.RowSel
    If mRow = 1 Then
        GridLeave.TextMatrix(mRow, 1) = ""
        GridLeave.TextMatrix(mRow, 2) = ""
        GridLeave.TextMatrix(mRow, 3) = ""
        GridLeave.TextMatrix(mRow, 4) = ""
        GridLeave.TextMatrix(mRow, 5) = ""
        GridLeave.TextMatrix(mRow, 6) = ""
        GridLeave.TextMatrix(mRow, 7) = ""
        GridLeave.TextMatrix(mRow, 8) = ""
    Else
        GridLeave.RemoveItem mRow
    End If
End Sub

Private Sub CmdQEdit_Click()
    Dim mRow As Integer
    mRow = GridQualification.RowSel
    txtQDegree.Text = GridQualification.TextMatrix(mRow, 1)
    txtQUniversity.Text = GridQualification.TextMatrix(mRow, 2)
    txtQPassDate.Text = GridQualification.TextMatrix(mRow, 3)
    txtQGrade.Text = GridQualification.TextMatrix(mRow, 4)
    CmbQCity.Text = GridQualification.TextMatrix(mRow, 5)
    CmbQCountry.Text = GridQualification.TextMatrix(mRow, 6)
End Sub

Private Sub CmdQInsert_Click()
    If GridQualification.Rows >= 2 And GridQualification.TextMatrix(1, 1) <> "" Then GridQualification.Rows = GridQualification.Rows + 1
    Dim i As Integer
    i = GridQualification.Rows
    GridQualification.Cols = 7
    
    GridQualification.TextMatrix(i - 1, 1) = txtQDegree.Text
    GridQualification.TextMatrix(i - 1, 2) = txtQUniversity.Text
    GridQualification.TextMatrix(i - 1, 3) = txtQPassDate.Text
    GridQualification.TextMatrix(i - 1, 4) = txtQGrade.Text
    GridQualification.TextMatrix(i - 1, 5) = CmbQCity.Text
    GridQualification.TextMatrix(i - 1, 6) = CmbQCountry.Text
    
    txtQDegree.Text = ""
    txtQUniversity.Text = ""
    txtQPassDate.Text = ""
    txtQGrade.Text = ""
    'ComboDataSelect CmbQCity, ""
    'ComboDataSelect CmbQCountry, ""
End Sub

Private Sub CmdQRemove_Click()
    Dim mRow As Integer
    mRow = GridQualification.RowSel
    If mRow = 1 Then
        GridQualification.TextMatrix(mRow, 1) = ""
        GridQualification.TextMatrix(mRow, 2) = ""
        GridQualification.TextMatrix(mRow, 3) = ""
        GridQualification.TextMatrix(mRow, 4) = ""
        GridQualification.TextMatrix(mRow, 5) = ""
        GridQualification.TextMatrix(mRow, 6) = ""
    Else
        GridQualification.RemoveItem mRow
    End If
End Sub

Private Sub CmdQualification_Click()
    If PicAddon.Visible = True Then
        PicAddon.Visible = False
        PicDed.Visible = False
        PicAddon.BackColor = &HC0C0C0
    Else
        PicAddon.Visible = True
        CmdQualification.BackColor = &H8080FF
        PicBasic.Visible = False
        'PicFamily.Visible = False
        CmdGen.BackColor = &HC0C0C0
        CmdBasic.BackColor = &HC0C0C0
        'CmdFamily.BackColor = &H00FFD1AD&
        PicPersonal.Visible = False
        PicDed.Visible = False
        CmdDeduction.BackColor = &HC0C0C0
    End If
End Sub

Private Sub DtDrLicExp_DateClick(ByVal DateClicked As Date)
     txtDrLicExpDt.Text = Format(DtDrLicExp.Value, "DD/MM/yyyy")
     DtDrLicExp.Visible = False
End Sub

Private Sub DtDrLicIssue_DateClick(ByVal DateClicked As Date)
     txtDrLicIssueDt.Text = Format(DtDrLicIssue.Value, "DD/MM/yyyy")
     DtDrLicIssue.Visible = False
End Sub

Private Sub DtPassportExp_DateClick(ByVal DateClicked As Date)
     txtPassportExpDt.Text = Format(DtPassportExp.Value, "DD/MM/yyyy")
     DtPassportExp.Visible = False
End Sub

Private Sub DtPassportissue_DateClick(ByVal DateClicked As Date)
         txtPassportIssueDt.Text = Format(DtPassportissue.Value, "DD/MM/yyyy")
     DtPassportissue.Visible = False
End Sub

Private Sub DtPermitExp_DateClick(ByVal DateClicked As Date)
     txtPermitExpDt.Text = Format(DtPermitExp.Value, "DD/MM/yyyy")
     DtPermitExp.Visible = False
End Sub

Private Sub DtPermitIssue_DateClick(ByVal DateClicked As Date)
     txtPermitIssueDt.Text = Format(DtPermitIssue.Value, "DD/MM/yyyy")
     DtPermitIssue.Visible = False
End Sub

Private Sub DtVisaExp_DateClick(ByVal DateClicked As Date)
     txtVisaexpDt.Text = Format(DtVisaExp.Value, "DD/MM/yyyy")
     DtVisaExp.Visible = False
End Sub

Private Sub dtVisaIssue_DateClick(ByVal DateClicked As Date)
     txtVisaIssueDt.Text = Format(dtVisaIssue.Value, "DD/MM/yyyy")
     dtVisaIssue.Visible = False
End Sub

Private Sub cmdRefresh_Click()
    TxtNAdrl1.Text = TxtLAdrl1.Text
    TxtNAdrl2.Text = TxtLAdrl2.Text
    TxtNAdrl3.Text = TxtLAdrl3.Text
    txtNFaxNo.Text = TxtLFaxNO.Text
    TxtNTelNo.Text = txtLocalTelNo.Text
    txtNPin.Text = txtLPin.Text
    ComboDataSelect cmbNcity, cmblCity.Text
    ComboDataSelect CmbNState, CmbLState.Text
    ComboDataSelect CmbNCountry, CmbLCountry.Text
End Sub

Private Sub cmdSave_Click()
    
    Dim rsData As New ADODB.Recordset, mEmpId As String
'    If UCase(lblMode.Caption) = "ADD MODE" Then
'        If txtReq.Text = "" Then
'            MsgBox "Requisation not selected,Can't Save ", vbOKOnly + vbInformation
'            Exit Sub
'        End If
'        If txtReq.Text <> "" Then
'            If Val(FindValue("Select isnull(Pending,0) From Requisation Where Replace(convert(varchar(11),docdate,106),' ','-')+Srl ='" + txtReq.Text + "'")) <= 0 Then
'                MsgBox "Pending requisation not found ,Can't Save ", vbOKOnly + vbInformation
'                Exit Sub
'            End If
'        End If
'    End If
    If CheckValidations() = False Then Exit Sub
    
    If UCase(lblMode.Caption) = "ADD MODE" Then
        mEmpId = FindValue("Select isnull(Max(Empid),0) From Employee")
            If mEmpId = "" Then mEmpId = "100001"
            If (Val(mEmpId) + 1) > 99999 And (Val(mEmpId) + 1) < 1000000 Then mEmpId = Trim(Str(Val(mEmpId) + 1))
            If (Val(mEmpId) + 1) > 9999 And (Val(mEmpId) + 1) < 100000 Then mEmpId = "1" + Trim(Str(Val(mEmpId) + 1))
            If (Val(mEmpId) + 1) > 999 And (Val(mEmpId) + 1) < 10000 Then mEmpId = "10" + Trim(Str(Val(mEmpId) + 1))
            If (Val(mEmpId) + 1) > 99 And (Val(mEmpId) + 1) < 1000 Then mEmpId = "100" + Trim(Str(Val(mEmpId) + 1))
            If (Val(mEmpId) + 1) > 9 And (Val(mEmpId) + 1) < 100 Then mEmpId = "1000" + Trim(Str(Val(mEmpId) + 1))
            If (Val(mEmpId) + 1) < 10 Then mEmpId = "10000" + Trim(Str(Val(mEmpId) + 1))
    Else
        mEmpId = lblEmpID.Caption
    End If
    
    If CmbDepartment.Text = "" Then
        MsgBox "Department not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbPost.Text = "" Then
        MsgBox "Post not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbPostJoin.Text = "" Then
        MsgBox "post join not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If OptReqNo.Value = True Then
    ElseIf OptReqYes.Value = True Then
        Dim mTotalemp As Double, mReqEmp As Double
        Dim mPlant As String, mSection As String, mDivision As String, mShift As String, mPosition As String
                            For i = Grid.FixedRows To Grid.Rows - 1
                                Dim mf As String
                                mf = Grid.TextMatrix(i, 2)
                                If UCase(mf) = "PLANT" Then
                                    mPlant = Grid.TextMatrix(i, 3)
                                ElseIf UCase(mf) = "SECTION" Then
                                    mSection = Grid.TextMatrix(i, 3)
                                ElseIf UCase(mf) = "DIVISION" Then
                                    mDivision = Grid.TextMatrix(i, 3)
                                ElseIf UCase(mf) = "SHIFT" Then
                                    mShift = Grid.TextMatrix(i, 3)
                                ElseIf UCase(mf) = "POSITION" Then
                                    mPosition = Grid.TextMatrix(i, 3)
                                End If
                            Next
                            
           mTotalemp = Val(FindValue("Select isnull(count(*),0) From Employee Inner Join Addonmas On Addonmas.empid=Employee.empid Inner Join Dept on Dept.Deptno = Employee.Deptno Inner Join Post on Post.Postno = Employee.PostNo Where F003 = '" + mPlant + "' And Dept.Dept ='" + CmbDepartment.Text + "' and F007 ='" + mDivision + "' and F004 ='" + mSection + "'   And F013 ='" + mShift + "' and Post.Post ='" + CmbPost.Text + "' and Employee.Status ='W'"))
           mReqEmp = Val(FindValue("Select isnull(sum(isnull(noofworkers,0)),0) From Crewsize Where Plant = '" + mPlant + "' And Department ='" + CmbDepartment.Text + "' and Division ='" + mDivision + "' and Section ='" + mSection + "' And Shift ='" + mShift + "' And Post = '" + CmbPost.Text + "'   "))
           If (mTotalemp + 1) > Val(mReqEmp) Then
                  MsgBox "Pending requirement not found ,Can't Save ", vbOKOnly + vbInformation
                  Exit Sub
           End If
    End If
    
    
    Xmain.gsDbDbf.BeginTrans
    
    Dim mLoan As String
    
    mLoan = Val(FindValue("Select isnull(totLoan,0) From   Employee Where Empid = '" + mEmpId + "' And BRanch = '" + gBranch + "'"))
    
    mStr = "Insert into EmployeeRev (AccNo, Add1, Add2, Add3, AuthIds, Authorise, Basic, BasicType, BkCode, BloodGroup, Branch, CateNo, CitizenId, City, ContExpiDt, ContIssuDt, ContNo, " _
                     & "  CountryNo, CPRExpiDt, CPRIssuDt, CPRNo, Deleted, Deptno, District, Dob, Doi, Doj, Dol, Dor, DoRv, DrvLicExpiDt, DrvLicIssuDt, DrvLicNo, EAdd1, EAdd2, EAdd3, " _
                     & "   ECity, EContactPerson, ECountry, EDistrict, EFax, Efname, Email, EmpCompId, EmpGrade, Empid, EmpType, Ename, EsicAppl, EsicNo, Esname, EState, ETel, Fax1, " _
                     & "   FPFAppl, FPFNo, FTE, GradeNo, HWSerial, LeftReason, LnOpen, LoanOpen, LWFappl, LWFNo, Married, MaxLoan, Monthly, MonthlyBasic, NAdd1, NAdd2, NAdd3, Narr, " _
                     & "    NCity, NCountryNo, NDistrict, NFax1, NPin, NPostBox, NState, NTel1, OtRate, OtUnit, Pan, PassportExpiDt, PassportIssuDt, PassPortNo, PayMode, PermitExpiDt, " _
                     & "   PermitIssuDt, PermitNo, PF, PfAppl, pfcode, PfNo, Photo, Pin, PostBox, PostNo, PostNoJoin, Prefix, ProfAmt, ProfAppl, PTNo, ReligionNo, RevDate, Sex, Signature, " _
                     & "   State, Status, SumPresent, TDSAmt, TDSAppl, Tel1, TotLoan, Touchvalue, Type, UnBasic, VisaExpiDt, VisaIssuDt, VisaNo, WkDays, WkHoli1, WkHoli2, HWSERIAL2, " _
                     & "   EnteredBy,  StateCode) " _
         & "  Select   AccNo, Add1, Add2, Add3, AuthIds, Authorise, Basic, BasicType, BkCode, BloodGroup, Branch, CateNo, CitizenId, City, ContExpiDt, ContIssuDt, ContNo,  " _
                     & "   CountryNo, CPRExpiDt, CPRIssuDt, CPRNo, Deleted, Deptno, District, Dob, Doi, Doj, Dol, Dor, DoRv, DrvLicExpiDt, DrvLicIssuDt, DrvLicNo, EAdd1, EAdd2, EAdd3, " _
                     & "   ECity, EContactPerson, ECountry, EDistrict, EFax, Efname, Email, EmpCompId, EmpGrade, Empid, EmpType, Ename, EsicAppl, EsicNo, Esname, EState, ETel, Fax1, " _
                     & "   FPFAppl, FPFNo, FTE, GradeNo, HWSerial, LeftReason, LnOpen, LoanOpen, LWFappl, LWFNo, Married, MaxLoan, Monthly, MonthlyBasic, NAdd1, NAdd2, NAdd3, Narr, " _
                     & "    NCity, NCountryNo, NDistrict, NFax1, NPin, NPostBox, NState, NTel1, OtRate, OtUnit, Pan, PassportExpiDt, PassportIssuDt, PassPortNo, PayMode, PermitExpiDt, " _
                     & "  PermitIssuDt, PermitNo, PF, PfAppl, pfcode, PfNo, Photo, Pin, PostBox, PostNo, PostNoJoin, Prefix, ProfAmt, ProfAppl, PTNo, ReligionNo, GETDATE(), Sex, Signature, " _
                     & "   State, Status, SumPresent, TDSAmt, TDSAppl, Tel1, TotLoan, Touchvalue, Type, UnBasic, VisaExpiDt, VisaIssuDt, VisaNo, WkDays, WkHoli1, WkHoli2, HWSERIAL2, " _
                     & "   EnteredBy,  StateCode    From Employee Where Empid = '" + mEmpId + "' And Branch = '" + gBranch + "'"

    
    Xmain.gsDbDbf.Execute mStr
    
    Xmain.gsDbDbf.Execute "Delete From Employee Where Empid = '" + mEmpId + "' And Branch = '" + gBranch + "'"
    
    OpenRsAdd rsData, "Employee"
    With rsData
        .AddNew
        NullValueCheck rsData
        !Empid = mEmpId
        !Ename = txtEName.Text
        !TotLoan = Val(mLoan)
        !Efname = txtFname.Text
        !Esname = txtSname.Text
        !DeptNo = FindValue("Select Code From Dept Where Branch ='" + gBranch + "' And Name ='" + CmbDepartment.Text + "'")
        !cateno = FindValue("Select catno From EmpCategory Where Branch ='" + gBranch + "' And Category ='" + CmbCategory.Text + "'")
        !PostNoJoin = FindValue("Select Code From Post Where Branch ='" + gBranch + "' And Name = '" + CmbPostJoin.Text + "'")
        !Postno = FindValue("Select Code From Post Where Branch ='" + gBranch + "' And Name = '" + CmbPost.Text + "'")
        !Gradeno = FindValue("Select GradeNO From Grade where Branch ='" + gBranch + "' And Grade ='" + CmbGrade.Text + "'")
        !cateno = FindValue("Select CAtno From EmpCategory Where Branch ='" + gBranch + "' And Category ='" + CmbCategory.Text + "'")
        If txtJoinDate.Text = "" Then txtJoinDate.Text = "01/01/1900"
            !DOJ = Format(txtJoinDate.Text, "DD-mmm-yyyy")
        If txtBirthDate.Text = "" Then
            txtBirthDate.Text = "01/01/1900"
        End If
        !DOB = Format(Replace(txtBirthDate.Text, "`", ""), "dd-mmm-yyyy")
        !DOI = Format(Replace(txtIncDate.Text, "`", ""), "dd-mmm-yyyy")
        !DOL = Format(Replace(txtLeaveDate.Text, "`", ""), "dd-mmm-yyyy")
        !DOR = Format(Replace(txtRetireDate.Text, "`", ""), "dd-mmm-yyyy")
        !DORV = Format(Replace(txtReviewDate.Text, "`", ""), "dd-mmm-yyyy")
        !Emptype = IIf(CmbSalType.ListIndex = -1, 0, CmbSalType.ListIndex)
        !EmpCompId = txtCompId.Text
        !AccNo = txtAccNo.Text
        !bkcode = FindValue("SELECT CODE FROM mASTER wHERE NAME ='" + txtBankName.Text + "'")
        !Branch = gBranch
        !HWSerial = gHWSerial
        !HWSerial2 = gHWSerial
        !MonthlyBasic = 1
        !TotLoan = txtTotLoanAmt.Text
        '!UptoDate = Format(Now, "dd-mmm-yyyy")
        !TouchValue = Format(Now, "yyyymmddhhmmss")
        !Authorise = "A00"
        !AuthIds = "SUPER"
        !EnteredBy = "SUPER"
        !Status = IIf(OptWorking.Value = True, "W", "L")
        !WKDays = 7
        !PayMode = IIf(CmbPaymentmode.ListIndex = -1, 0, CmbPaymentmode.ListIndex)
        !Basic = Val(txtBasic.Text)
        !Prefix = CmbPrefix.ListIndex
       ' Dim mShift As String
       ' mShift = FindValue("Select isnull(shiftno,'') From Shift where shift ='" + CmbShift.Text + "'")
       ' !Shiftno = mShift
        '!SumPresent = Val(txtPdays.Text)
        !wkHoli1 = CmbWH1.Text
        !wkHoli2 = CmbWh2.Text
        !Sex = IIf(OptMale.Value = True, "M", "F")
        !Married = IIf(OptMarriedYes.Value = True, 1, 0)
        '!SeniorCitizen = IIf(OptSeniorYes.Value = True, 1, 0)
        !Type = CmbSalType.ListIndex
        !Add1 = Trim(TxtLAdrl1.Text)
        !Add2 = Trim(TxtLAdrl2.Text)
        !Add3 = Trim(TxtLAdrl3.Text)
        !City = cmblCity.Text
        !Pin = txtLPin.Text
        !District = cmblCity.Text
        !State = CmbLState.Text
        Dim mRecordSet As New ADODB.Recordset
        mRecordSet.Open "Select * From Tfatcountry Where Name = '" + CmbLCountry.Text + "'", Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
        If mRecordSet.EOF <> True Then
             !CountryNo = mRecordSet!Code
        End If
        mRecordSet.Close
       ' !SeniorCitizen = mSenior
        !nAdd1 = Trim(TxtNAdrl1.Text)
        !nAdd2 = Trim(TxtNAdrl2.Text)
        !nAdd3 = Trim(TxtNAdrl3.Text)
        !nCity = Trim(cmbNcity.Text)
        !nPin = txtNPin.Text
        !nDistrict = cmbNcity.Text
        !nState = CmbNState.Text
        mRecordSet.Open "Select * From Tfatcountry Where Name = '" + CmbNCountry.Text + "'", Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
        If mRecordSet.EOF <> True Then
             !nCountryNo = mRecordSet!Code
        End If
        mRecordSet.Close
        !Email = txtEmail.Text
        !Branch = gBranch
        !HWSerial = "SPL078"
        !HWSerial2 = "SPL078"
        !TouchValue = Format(Now, "yyyymmddhhmmss")
        !Authorise = "A00"
        !AuthIds = "SUPER"
        !EnteredBy = FrmPassWord.gUser
        !Tel1 = txtLocalTelNo.Text
        !NTel1 = TxtNTelNo.Text
        !Fax1 = TxtLFaxNO.Text
        !NFax1 = txtNFaxNo.Text
        !ReligionNo = FindValue("Select Religionno From Religion Where Branch = '" + gBranch + "' And Religion = '" + CmbReligion.Text + "'")
        !ProfAppl = chkPf.Value
        !PTNo = txtPTNo.Text
        !StateCode = "030"
        !PF = chkPf.Value
        !pfappl = chkPf.Value
        !PFNO = txtPFNO.Text
        !LWFappl = ChkLWF.Value
        !LWFNo = txtLWFNo.Text
        !FPFAppl = chkFPF.Value
        !FPFNo = txtfpfno.Text
        !ESICappl = ChkESIC.Value
        !EsicNo = txtESICNo.Text
        !tdsappl = chkTDS.Value
        !Pan = txtPANNO.Text
        If OptLocal.Value = True Then
            !Type = 1
        Else
            !Type = 0
        End If
        !Bloodgroup = cmbBlood.Text
      
        !TDSAmt = txtTDSAmt.Text
        !MaxLoan = txtMaxLoanAmt.Text
        
        !Permitno = txtPermit.Text
        !PermitIssudt = Format(txtPermitIssueDt.Text, "DD-MMM-YYYY")
        !PermitExpidt = Format(txtPermitExpDt.Text, "DD-MMM-YYYY")
        
        !Contno = txtContract.Text
        !ContIssudt = Format(txtContractIssueDt.Text, "DD-MMM-YYYY")
        !ContExpidt = Format(txtContractexpdt.Text, "DD-MMM-YYYY")
        
        !Visano = txtVisa.Text
        !VisaIssudt = Format(txtVisaIssueDt.Text, "DD-MMM-YYYY")
        !VisaExpidt = Format(txtVisaexpDt.Text, "DD-MMM-YYYY")
        
        !Passportno = txtVisa.Text
        !PassportIssudt = Format(txtPassportIssueDt.Text, "DD-MMM-YYYY")
        !PassportExpidt = Format(txtPassportExpDt.Text, "DD-MMM-YYYY")
        !Citizenid = txtCitizen.Text
        
        .Update
        .Close
    End With
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AddonMasRev' And Column_Name='RecordKey'") <> "" Then
        mStr = " Alter Table AddonMasRev Drop column Recordkey "
        Xmain.gsDbDbf.Execute mStr
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AddonMas' And Column_Name='RecordKey'") <> "" Then
        mStr = " Alter Table AddonMas Drop column Recordkey "
        Xmain.gsDbDbf.Execute mStr
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AddonMasRev' And Column_Name='RecKey'") <> "" Then
        mStr = " Alter Table AddonMasRev Drop column RecKey "
        Xmain.gsDbDbf.Execute mStr
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AddonMas' And Column_Name='RecKey'") <> "" Then
        mStr = " Alter Table AddonMas Drop column RecKey "
        Xmain.gsDbDbf.Execute mStr
    End If
    
    Xmain.gsDbDbf.Execute "Insert into AddonMasRev (AuthIds, Authorise, Deleted, EmpID, F001, HWSerial,Touchvalue, EnteredBy, HWSERIAL2, F002, F003, F004, F005, F006, F007, F008,F009, F010, F011, F012, F013, F014, F015, F016, F017 )  Select AuthIds, Authorise, Deleted, EmpID, F001, HWSerial,Touchvalue, EnteredBy, HWSERIAL2, F002, F003, F004, F005, F006, F007, F008,F009, F010, F011, F012, F013, F014, F015, F016, F017   From AddonMas Where  Empid = '" + mEmpId + "'"
    
        If UCase(lblMode.Caption) <> "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Delete From AddonMas Where Empid = '" + mEmpId + "'"
        End If
         Dim rsAddon As New ADODB.Recordset
                        With rsAddon
                            OpenRsAdd rsAddon, "AddonMas"
                            .AddNew
                            !Empid = mEmpId
                            For i = Grid.FixedRows To Grid.Rows - 1
                                'Dim mf As String
                                mf = Grid.TextMatrix(i, 1)
                                rsAddon.Fields("" + mf + "") = Grid.TextMatrix(i, 3)
                            Next
                            .Update
                            .Close
                        End With
        
  '  rsData.Close
    'Dim i As Integer
    
        If UCase(lblMode.Caption) <> "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Delete From EmployeeLeave Where Branch='" + gBranch + "' and  Empid = '" + mEmpId + "'"
        End If
        ' Dim rsAddon As New ADODB.Recordset
                        For i = GridLeave.FixedRows To GridLeave.Rows - 1
                                'Dim mf As String
                                mf = GridLeave.TextMatrix(i, 1)
                                If GridLeave.TextMatrix(i, 1) <> "" Then
                                    With rsAddon
                                        OpenRsAdd rsAddon, "EmployeeLeave"
                                        .AddNew
                                        !Empid = mEmpId
                                        !Branch = gBranch
                                        !EnteredBy = FrmPassWord.gUser
                                        !AuthIds = !EnteredBy
                                        !SalType = "S"
                                        !HWSerial = ""
                                        !HWSerial2 = ""
                                        !Leave = GridLeave.TextMatrix(i, 1)
                                        !FromDate = Format(GridLeave.TextMatrix(i, 3), "DD-MMM-YYYY")
                                        !ToDate = Format(GridLeave.TextMatrix(i, 4), "DD-MMM-YYYY")
                                        !Total = Val(Grid.TextMatrix(i, 5))
                                        !Balance = Val(Grid.TextMatrix(i, 6))
                                        !Rate = Val(GridLeave.TextMatrix(i, 10))
                                        GridLeave.Row = i
                                        GridLeave.Col = 7
                                        If GridLeave.CellPicture = Piccheck.Picture Then
                                            !Remaining = 1
                                        End If
                                        GridLeave.Row = i
                                        GridLeave.Col = 8
                                        If GridLeave.CellPicture = Piccheck.Picture And !Remaining = 0 Then
                                            !Remaining = 2
                                        End If
                                        GridLeave.Row = i
                                        GridLeave.Col = 9
                                        If GridLeave.CellPicture = Piccheck.Picture And !Remaining = 0 Then
                                            !Remaining = 3
                                        End If
                                        .Update
                                        .Close
                                    End With
                                End If
                         Next
    
    
  '  Xmain.gsDbDbf.Execute "Insert Into EmpFamilyrev Select * From EmpFamily Where Branch = '" + gBranch + "'  And EmpCode = '" + mEmpid + "'"
    
    Xmain.gsDbDbf.Execute "Delete From EmpFamily Where Branch = '" + gBranch + "'  And EmpCode = '" + mEmpId + "'"
            
    For i = 1 To GridFamily.Rows - 1
        If GridFamily.TextMatrix(i, 1) <> "" Then
            OpenRsAdd rsData, "EmpFamily"
            With rsData
                .AddNew
                NullValueCheck rsData
                !EmpCode = mEmpId
                !Branch = gBranch
                !FlyMemName = GridFamily.TextMatrix(i, 2)
                !FlyMemEmpAdd = GridFamily.TextMatrix(i, 5)
                If UCase(GridFamily.TextMatrix(i, 4)) = "NA" Or GridFamily.TextMatrix(i, 4) = "" Then
                    !FlyMemDOB = "01/01/1900"
                Else
                    !FlyMemDOB = Format(GridFamily.TextMatrix(i, 4), "DD/MM/YYYY")
                End If
                !FlyMemOcup = GridFamily.TextMatrix(i, 3)
                !Relation = GridFamily.TextMatrix(i, 1)
                !HWSerial = gHWSerial
                !HWSerial2 = gHWSerial
                !TouchValue = Format(Now, "yyyymmddhhmmss")
                !Authorise = "A00"
                !AuthIds = "SUPER"
                !EnteredBy = "SUPER"
                .Update
                .Close
            End With
        End If
    Next
    
    
    Dim rsEmp As New ADODB.Recordset
        Xmain.gsDbDbf.Execute "Delete From EmpImage Where Branch = '" + gBranch + "'  And Empid = '" + mEmpId + "'"
        OpenRsAdd rsEmp, "EmpImage"
        If Not SavePictureToDB(rsEmp, dlgDialog.FileName) Then
            'MsgBox "Save was unsuccessful :(", vbOKOnly + _
            vbExclamation, "Oops!"
            'Exit Sub
        End If
        On Error Resume Next
        rsEmp.Close
        
        'If UCase(lblMode.Caption) = "ADD MODE" Then
        '    Xmain.gsDbDbf.Execute "Update Requisation Set Pending = Pending -1 Where Replace(convert(varchar(11),docdate,106),' ','-') + Srl ='" + txtReq.Text + "'"
        'End If
        
        
    Xmain.gsDbDbf.CommitTrans
    
    cmdSave.Enabled = False
    cmdChange.Enabled = False
    cmdAdd.Enabled = True
    MsgBox "Saved Succesfully ", vbOKOnly + vbInformation
    lblMode.Caption = "View Mode"
    PicBasic.Enabled = False
    PicDed.Enabled = False
    PicPersonal.Enabled = False
    PicAddon.Enabled = False
    txtFname.Enabled = False
    txtCompId.Enabled = False
    CmbPrefix.Enabled = False
    CmdFind.Enabled = True
End Sub

Private Sub Command1_Click()
    With dlgDialog
        .DialogTitle = "Open Image File...."
        .Filter = "Image Files (*.gif; *.bmp;*.jpeg ;*.jpg)| *.gif;*.bmp;*.Jpg;*.jpeg"
        .CancelError = True
procReOpen:
         .ShowOpen
         
        If .FileName = "" Or (Image1.Width > 2160 And Image1.Height > 2370) Then
            MsgBox "Invalid filename or file not found.", _
                vbOKOnly + vbExclamation, "Oops!"
            GoTo procReOpen
        Else
            Image1.Picture = LoadPicture(.FileName)
        End If
           
    End With
End Sub

Private Sub DtExp_DateClick(ByVal DateClicked As Date)
        txtDocExpDt.Text = Format(DtExp.Value, "DD/MM/yyyy")
        DtExp.Visible = False
End Sub

Private Sub DtIssue_DateClick(ByVal DateClicked As Date)
        txtDocIssueDt.Text = Format(DtIssue.Value, "DD/MM/yyyy")
        DtIssue.Visible = False
End Sub

Private Sub Form_Load()
'    Me.Height = 9510
'    Me.Width = 15390
'    Me.Top = 100
'    Me.Left = 100
'
    gBranch = "HO"
    Me.Top = 0
    Me.Left = 100
    Me.Height = Screen.Height - 500
    Me.Width = Screen.Width - 500
    PicDed.Width = Me.Width - 500
    PicBasic.Width = Me.Width - 500
    PicPersonal.Width = Me.Width - 500
    PicAddon.Width = Me.Width - 500
    PicBottom.Width = Me.Width
    PicTitle.Width = Me.Width - 500
    PicHeader.Width = Me.Width
    Line1.X2 = Me.Width
    Line2.X2 = Me.Width
    'Line5.X2 = Line1.X2
    Line4.X2 = Line1.X2
    Line6.X2 = Line1.X2
    CmdFind.Left = Me.Width / 2
        
    cmdCancel.Left = Me.Width - (cmdCancel.Width + 100)
    cmdSave.Left = Me.Width - (cmdSave.Width + cmdCancel.Width + 100)
    cmdClose.Left = Me.Width - (cmdClose.Width + 200)
    
    
    cmdSave.Enabled = False
    gBranch = "HO"
    
    'DtExp.Value = Format(Now, "DD/MM/YYYY")
'    DtIssue.Value = Format(Now, "DD/MM/YYYY")
'    calBirth.Value = Format(Now, "DD/MM/YYYY")
'    CalLeave.Value = Format(Now, "DD/MM/YYYY")
'    CalRetire.Value = Format(Now, "DD/MM/YYYY")
'    CalIncriment.Value = Format(Now, "DD/MM/YYYY")
'    CalJoin.Value = Format(Now, "DD/MM/YYYY")
'    CalPass.Value = Format(Now, "DD/MM/YYYY")
    CalFBirth.Value = Format(Now, "DD/MM/YYYY")
    
    CmdGen_Click
    
    Set cnnDataBase = Nothing
    
    Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    
    Dim rsFind As New ADODB.Recordset
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='RecordKey'") <> "" Then
              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Drop Column RecordKey "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Employee' And Column_Name='RecordKey'") <> "" Then
              Xmain.gsDbDbf.Execute "Alter Table Employee Drop Column RecordKey "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpFamily' And Column_Name='RecordKey'") <> "" Then
              Xmain.gsDbDbf.Execute "Alter Table EmpFamily Drop Column RecordKey "
        End If
    
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Post' And Column_Name='Name'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Post Add Name varchar(100)"
              Xmain.gsDbDbf.Execute "Update Post Set Name = Post "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Post' And Column_Name='Code'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Post Add Code varchar(100)"
              Xmain.gsDbDbf.Execute "Update Post Set Code = PostNo "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Grade' And Column_Name='Name'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Grade Add Name varchar(100)"
              Xmain.gsDbDbf.Execute "Update Grade Set Name = Grade "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Grade' And Column_Name='Code'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Grade Add Code varchar(100)"
              Xmain.gsDbDbf.Execute "Update Grade Set Code = GradeNo "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Dept' And Column_Name='Code'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Dept Add Name varchar(100)"
              Xmain.gsDbDbf.Execute "Update Dept Set Name = Dept "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Dept' And Column_Name='Code'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Dept Add Code varchar(100)"
              Xmain.gsDbDbf.Execute "Update Dept Set Code = DeptNo "
        End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation'") = "" Then
        Xmain.gsDbDbf.Execute "Create Table Requisation (Post varchar(100),Plant Varchar(254),Shift varchar(10),Department varchar(254), Division varchar(254),DyDivision varchar(254),Section varchar(254),Noofworkers Int,NosofEmp Money,Required Money ,Remark Varchar(254),ReqBy Varchar(100))"
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation' And Column_Name='Pending'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Requisation Add Pending Money"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation' And Column_Name='Srl'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Requisation Add Srl varchar(100)"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation' And Column_Name='Docdate'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Requisation Add Docdate Datetime"
    End If
    
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All select Code,Name from TfatCountry Order By 2", Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbLCountry.AddItem .Fields(1)
                CmbNCountry.AddItem .Fields(1)
                'CmbQCountry.AddItem .Fields(1)
                CmbFBirthCountry.AddItem .Fields(1)
               ' CmbCBirth.AddItem .Fields(1)
                'CmbExpCountry.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All select Deptno,Dept from Dept Where Branch = '" + gBranch + "' Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbDepartment.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All select Catno,Category from EmpCategory Where Branch = '" + gBranch + "' Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        CmbCategory.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbCategory.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
     With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All select Code,Name from Master Where Basegr ='B' Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        txtBankName.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                txtBankName.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All Select Code,Leave from Leave Where Branch = '" + gBranch + "' Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        CmbLeave.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbLeave.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All select Shiftno,Shift from Shift Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbShift.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
     'CmbNationality
'    If FindValue("Select Name From sysobjects where Name = 'Nationality'") <> "" Then
'    With rsFind
'        .CursorLocation = adUseClient
'        .Open "Select '' Union All select NationalityName from Nationality Order By 1", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
'        If .EOF = False Then
'            .MoveFirst
'            Do While .EOF = False
'                CmbNationality.AddItem .Fields(0)
'                CmbPrevNationality.AddItem .Fields(0)
'                .MoveNext
'            Loop
'        End If
'        .Close
'    End With
'    End If
     With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All Select PostNo,Post from Post Where Branch ='" + gBranch + "' Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbPostJoin.AddItem .Fields(1)
                CmbPost.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All select GradeNo,Grade from grade Where Branch ='" + gBranch + "' Order By 1", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbGrade.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All select Religionno,Religion from Religion Where Branch ='" + gBranch + "' Order By 1", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbReligion.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
'        If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Qualification'") = "" Then
'               Xmain.gsDbDbf.Execute "Create Table Qualification (Empid Varchar(11),Branch Varchar(6), Degree Varchar(100), University Varchar(254), PassedDate DateTime, Grade Varchar(100), Country Varchar(100), State Varchar(100)) "
'        End If
'        If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Experience'") = "" Then
'               Xmain.gsDbDbf.Execute "Create Table Experience  (Empid Varchar(11),Branch Varchar(6),CompanyName Varchar(254), Designation Varchar(100), FromDate DateTime , ToDate DateTime , LastSalary Money, ContactPerson Varchar(100), ReasonforLeave Varchar(254), Country Varchar(100), City Varchar(100))"
'        End If
        If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Documents'") = "" Then
               Xmain.gsDbDbf.Execute "Create Table Documents  (Empid Varchar(11),Branch Varchar(6),DocNo Varchar(100), DocType Varchar(254), IssueDate DateTime, ExpDate DateTime,Remarks Text)"
        End If
'        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='Nationality'") = "" Then
'              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add Nationality varchar(100)"
'              Xmain.gsDbDbf.Execute "Update EmpAddress Set Nationality = '' "
'        End If
'        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='PrevNationality'") = "" Then
'              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add PrevNationality varchar(100)"
'              Xmain.gsDbDbf.Execute "Update EmpAddress Set PrevNationality = '' "
'        End If
'        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='MobileNo'") = "" Then
'              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add MobileNo varchar(100)"
'              Xmain.gsDbDbf.Execute "Update EmpAddress Set MobileNo = '' "
'        End If
        
'        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='Branch'") = "" Then
'              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add Branch varchar(100)"
'              Xmain.gsDbDbf.Execute "Update EmpAddress Set Branch = '' "
'        End If
'        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='BirthPlace'") = "" Then
'              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add BirthPlace varchar(100)"
'              Xmain.gsDbDbf.Execute "Update EmpAddress Set BirthPlace = '' "
'        End If
'        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='BirthCountry'") = "" Then
'              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add BirthCountry varchar(100)"
'              Xmain.gsDbDbf.Execute "Update EmpAddress Set BirthCountry = '' "
'        End If
             
        If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpImage'") = "" Then
              Xmain.gsDbDbf.Execute "Create Table EmpImage (Empid varchar(10),Imagename image,Branch varchar(6))"
        End If
        
    
    ComboDataSelect CmbPaymentmode, "Cash"
    
    PicBasic.Enabled = False
    PicDed.Enabled = False
    PicPersonal.Enabled = False
    PicAddon.Enabled = False
    txtFname.Enabled = False
    txtCompId.Enabled = False
    CmbPrefix.Enabled = False
    CmbWH1.Text = "(none)"
    CmbWh2.Text = "(none)"
    SetData
End Sub
Public Sub SetData()
    Grid.Rows = 1:    Grid.Rows = 2: Grid.FixedRows = 1
    Dim rsAddon As New ADODB.Recordset, i As Integer, mDate As String, mGrp As String
    mDate = MMddYY(FindValue("Select Getdate()"))
    rsAddon.CursorLocation = adUseClient
    rsAddon.Open "Select fld,head,fldtype,reqd,Convert(varchar(1000),Eqsn) as Eqsn,Convert(Varchar(1000),QueryText) as QueryText From Addons where Hide<>'Y' And subtype='@E' and branch='" + gBranch + "' group by fld,head,fldtype,reqd,COnvert(Varchar(1000),Eqsn),COnvert(Varchar(1000),QueryText) order by fld", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If rsAddon.EOF = False Then
        rsAddon.MoveFirst
        With Grid
            .Rows = 1
            .Cols = 8
            .TextMatrix(0, 1) = "Sno."
            .TextMatrix(0, 2) = "Heading"
            .TextMatrix(0, 3) = "Value"
            .TextMatrix(0, 4) = "Type"
            .TextMatrix(0, 5) = "Reqd."
            .TextMatrix(0, 6) = "Eqsn"
            .TextMatrix(0, 7) = "Query"
            
            Do Until rsAddon.EOF
                .Rows = .Rows + 1
                mRow = .Rows - 1
                .TextMatrix(mRow, 1) = rsAddon.Fields("fld")
                .TextMatrix(mRow, 2) = rsAddon.Fields("head")
                .TextMatrix(mRow, 3) = ""
                .TextMatrix(mRow, 4) = rsAddon.Fields("FldType")
                .TextMatrix(mRow, 5) = rsAddon.Fields("reqd")
                .TextMatrix(mRow, 6) = rsAddon.Fields("Eqsn")
                .TextMatrix(mRow, 7) = rsAddon.Fields("QueryText")
                rsAddon.MoveNext
            Loop
            
            .ColWidth(0) = 0
            .ColWidth(1) = 600
            .ColWidth(2) = 1500
            .ColWidth(4) = 0
            .ColWidth(5) = 0
            .ColWidth(6) = 0
            .ColWidth(7) = 0
            .ColWidth(3) = Grid.Width - 2500
            .FixedRows = 1
            .FixedCols = 2
            .ColAlignment(3) = 1
        End With
    End If
    
    'If gSubtype <> "GT" Then GetDataEdit
    
    'If gSubtype = "GT" And UCase(gEntrymode) = "ADD" Then PickData
    'If gSubtype = "GT" And UCase(gEntrymode) <> "ADD" Then GetDataEdit
    rsAddon.Close
End Sub

Private Sub MonthView2_DateClick(ByVal DateClicked As Date)
        txtTodtExp.Text = Format(CalTodateExp.Value, "DD/MM/yyyy")
        CalFromDateExp.Visible = False
End Sub

Private Sub jcbutton1_Click()
    
End Sub

Private Sub Frm_Click()

End Sub

Private Sub Label92_Click()

End Sub

Private Sub TxtAddon10_Change()
'    If IsNumeric(TxtAddon10.Text) = False Then
'        If Len(TxtAddon10.Text) >= 2 Then
'            TxtAddon10.Text = Left(TxtAddon10.Text, Len(TxtAddon10.Text) - 1)
'           TxtAddon10.SelStart = Len(TxtAddon10.Text)
'        Else
'            TxtAddon10.Text = ""
'        End If
'    End If
End Sub

Private Sub TxtAddon10_LostFocus()
    calbasic
End Sub

Private Sub txtAddon11_Change()
'    If IsNumeric(txtAddon11.Text) = False Then
'        If Len(txtAddon11.Text) >= 2 Then
'            txtAddon11.Text = Left(txtAddon11.Text, Len(txtAddon11.Text) - 1)
'            txtAddon11.SelStart = Len(txtAddon11.Text)
'        Else
'            txtAddon11.Text = ""
'        End If
'    End If
End Sub

Private Sub txtAddon11_LostFocus()
    calbasic
End Sub

Private Sub txtAddon12_LostFocus()
    calbasic
End Sub

Private Sub txtAddon13_LostFocus()
    calbasic
End Sub

Private Sub txtAddon14_LostFocus()
    calbasic
End Sub

Private Sub txtAddon15_Change()
'    If IsNumeric(txtAddon15.Text) = False Then
'        If Len(txtAddon15.Text) >= 2 Then
'            txtAddon15.Text = Left(txtAddon15.Text, Len(txtAddon15.Text) - 1)
'            txtAddon15.SelStart = Len(txtAddon15.Text)
'        Else
'            txtAddon15.Text = ""
'        End If
'    End If
End Sub

Private Sub txtAddon15_LostFocus()
    calbasic
End Sub

Private Sub txtAddon16_LostFocus()
    calbasic
End Sub

 
Private Sub txtAddon20_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 115 Then
        With FrmMaster
            .Show vbModal
            If .Tag <> "" Then
                txtAddon20.Text = .Tag
            End If

        End With
        Unload FrmMaster
    End If
End Sub

Private Sub TxtAddon7_Change()
'    If IsNumeric(TxtAddon7.Text) = False Then
'        If Len(TxtAddon7.Text) >= 2 Then
'            TxtAddon7.Text = Left(TxtAddon7.Text, Len(TxtAddon7.Text) - 1)
'            TxtAddon7.SelStart = Len(TxtAddon7.Text)
'        Else
'            TxtAddon7.Text = ""
'        End If
'    End If
End Sub

Private Sub TxtAddon7_LostFocus()
    calbasic
End Sub

Private Sub TxtAddon8_Change()
'    If IsNumeric(TxtAddon8.Text) = False Then
'        If Len(TxtAddon8.Text) >= 2 Then
'            TxtAddon8.Text = Left(TxtAddon8.Text, Len(TxtAddon8.Text) - 1)
'            TxtAddon8.SelStart = Len(TxtAddon8.Text)
'        Else
'            TxtAddon8.Text = ""
'        End If
'    End If
End Sub

Private Sub TxtAddon8_LostFocus()
   calbasic
End Sub

Private Sub TxtAddon9_Change()
'    If IsNumeric(TxtAddon9.Text) = False Then
'        If Len(TxtAddon9.Text) >= 2 Then
'            TxtAddon9.Text = Left(TxtAddon9.Text, Len(TxtAddon9.Text) - 1)
'            TxtAddon9.SelStart = Len(TxtAddon9.Text)
'        Else
'            TxtAddon9.Text = ""
'        End If
'    End If
End Sub

Private Sub TxtAddon9_LostFocus()
    calbasic
End Sub

Private Sub Grid_Click()
    If Grid.ColSel <> 3 Then
        cmbAddon.Visible = False
        Exit Sub
    End If
    If Grid.TextMatrix(Grid.RowSel, 1) = "" Then Exit Sub
    mRow = Grid.RowSel
    cmbAddon.Clear
    If Trim(Grid.TextMatrix(mRow, 7)) <> "" Then
        comboboxaddfromdata cmbAddon, Trim(Grid.TextMatrix(mRow, 7)), ""
        If cmbAddon.ListCount > 0 Then cmbAddon.ListIndex = 0
    Else
        Call comboboxaddfromdata(cmbAddon, "Select dft from addons where subtype='@E' and fld='" + Grid.TextMatrix(mRow, 1) + "' order by fld", "dft")
    End If
    cmbAddon.Text = Grid.TextMatrix(mRow, 3)
    Grid.Row = mRow
    Grid.Col = 3
    cmbAddon.Top = Grid.Top + Grid.CellTop
    cmbAddon.Left = Grid.Left + Grid.CellLeft
    cmbAddon.Width = Grid.CellWidth
    cmbAddon.Visible = True
    cmbAddon.SetFocus

End Sub
Private Sub cmbAddon_Change()
    Grid.TextMatrix(Grid.RowSel, 3) = cmbAddon.Text
End Sub

Private Sub cmbAddon_Click()
    Grid.TextMatrix(Grid.RowSel, 3) = cmbAddon.Text
End Sub

Private Sub cmbAddon_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If (Grid.Rows - 1) > Grid.RowSel Then
            Grid.RowSel = Grid.RowSel + 1
            'Grid.RowSel = mRow
            Grid.ColSel = 3
            Grid_Click
        Else
            cmbAddon.Visible = False
            'CmdAccept.SetFocus
        End If
    ElseIf KeyCode = 27 Then
        cmbAddon.Visible = False
    End If
End Sub

Private Sub GridLeave_Click()
    Dim mRow As Integer, mCol As Integer
    mRow = GridLeave.RowSel
    mCol = GridLeave.ColSel
    GridLeave.Col = mCol
    GridLeave.Row = mRow
    If GridLeave.TextMatrix(mRow, 1) = "" Then Exit Sub
    If mCol = 3 Or mCol = 4 Then
        NewDate.Text = Now
        If GridLeave.TextMatrix(mRow, mCol) <> "" Then NewDate.Text = GridLeave.TextMatrix(mRow, mCol)
        NewDate.Move GridLeave.Left + GridLeave.CellLeft, GridLeave.Top + GridLeave.CellTop, GridLeave.CellWidth
        NewDate.Visible = True
        NewDate.SetFocus
    ElseIf mCol = 5 Or mCol = 6 Then
        TxtValue.Text = Now
        If GridLeave.TextMatrix(mRow, mCol) <> "" Then TxtValue.Text = GridLeave.TextMatrix(mRow, mCol)
        TxtValue.Move GridLeave.Left + GridLeave.CellLeft, GridLeave.Top + GridLeave.CellTop, GridLeave.CellWidth
        TxtValue.Visible = True
        TxtValue.SetFocus
    ElseIf mCol = 10 Then
        TxtValue.Text = Now
        If GridLeave.TextMatrix(mRow, mCol) <> "" Then TxtValue.Text = GridLeave.TextMatrix(mRow, mCol)
        TxtValue.Move GridLeave.Left + GridLeave.CellLeft, GridLeave.Top + GridLeave.CellTop, GridLeave.CellWidth
        TxtValue.Visible = True
        TxtValue.SetFocus
    ElseIf mCol >= 7 And mCol <= 9 Then
        'If mCol = 7 Then
            GridLeave.Row = mRow
            GridLeave.Col = mCol
            If GridLeave.CellPicture = Piccheck.Picture Then
                Set GridLeave.CellPicture = Picuncheck.Picture
            Else
                Set GridLeave.CellPicture = Piccheck.Picture
            End If
        'End If
    Else
        NewDate.Visible = False
        TxtValue.Visible = False
    End If
End Sub

Private Sub NewDate_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Grid.TextMatrix(Grid.RowSel, Grid.ColSel) = Format(NewDate.Text, "DD/MMM/YYYY")
        NewDate.Visible = False
    End If
End Sub

Private Sub txtBirthDate_Click()
    calBirth.Visible = True
    CalJoin.Visible = False
    CalIncriment.Visible = False
    CalLeave.Visible = False
    CalIncriment.Visible = False
    CalRetire.Visible = False
End Sub


Private Sub txtDrLicExpDt_Click()
    DtPermitExp.Visible = False
    DtPermitIssue.Visible = False
End Sub


Private Sub txtDrLicIssueDt_Click()
    DtDrLicExp.Visible = False
    DtDrLicIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPermitExp.Visible = False
    DtPermitIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtDrLicIssue.Visible = True
End Sub


Private Sub txtExpDt_Click()
    DtExp.Visible = True
End Sub

Private Sub txtBirthDate_LostFocus()
    If IsDate(txtBirthDate.Text) = False And txtBirthDate.Text <> "" Then
        MsgBox "Not valid date", vbOKOnly + vbInformation
        txtBirthDate.SetFocus
        calBirth.Visible = False
    End If
End Sub

Private Sub txtDed_Change(Index As Integer)
'    If IsNumeric(txtDed(Index).Text) = False Then
'        If Len(txtDed(Index).Text) >= 2 Then
'            txtDed(Index).Text = Left(txtDed(Index).Text, Len(txtDed(Index).Text) - 1)
'            txtDed(Index).SelStart = Len(txtDed(Index).Text)
'        Else
'            txtDed(Index).Text = ""
'        End If
'    End If
End Sub
Private Sub txtDocExpDt_Click()
    If DtExp.Visible = True Then
        DtExp.Visible = False
    Else
        DtExp.Visible = True
    End If
End Sub

Private Sub txtDocExpDt_LostFocus()
    If IsDate(txtDocExpDt.Text) = False And txtDocExpDt.Text <> "" Then
        MsgBox "Not valid date", vbOKOnly + vbInformation
        txtDocExpDt.SetFocus
    End If
End Sub

Private Sub txtDocIssueDt_Click()
    If DtIssue.Visible = True Then
        DtIssue.Visible = False
    Else
        DtIssue.Visible = True
    End If
End Sub

Private Sub txtDocIssueDt_LostFocus()
    If IsDate(txtDocIssueDt.Text) = False And txtDocIssueDt.Text <> "" Then
        MsgBox "Not valid date", vbOKOnly + vbInformation
        txtDocIssueDt.SetFocus
    End If
End Sub

Private Sub txtExpFromDt_Click()
    If CalFromDateExp.Visible = True Then
        CalFromDateExp.Visible = False
    Else
        CalFromDateExp.Visible = True
    End If
End Sub

Private Sub txtExpFromDt_LostFocus()
    If IsDate(txtExpFromDt.Text) = True And txtExpFromDt.Text <> "" Then
    Else
        MsgBox "Not valid date", vbOKOnly + vbInformation
        txtExpFromDt.SetFocus
    End If
End Sub

Private Sub txtExpSalary_Change()
    If IsNumeric(txtExpSalary.Text) = False Then
        txtExpSalary.Text = ""
    End If
End Sub

Private Sub txtExpTodt_Click()
    If CalTodateExp.Visible = True Then
    Else
        CalTodateExp.Visible = False
    End If
End Sub

Private Sub txtExpTodt_LostFocus()
    If IsDate(txtExpTodt.Text) = False And txtExpTodt.Text <> "" Then
        MsgBox "Not valid date", vbOKOnly + vbInformation
        txtExpTodt.SetFocus
    End If
End Sub

Private Sub txtFBirthDt_Click()
     If CalFBirth.Visible = True Then
        CalFBirth.Visible = False
     Else
        CalFBirth.Visible = True
     End If
End Sub

Private Sub txtFromDtExp_Click()
    If CalFromDateExp.Visible = True Then
        CalFromDateExp.Visible = False
    Else
        CalFromDateExp.Visible = True
    End If
End Sub

Private Sub txtFBirthDt_LostFocus()
    If IsDate(txtFBirthDt.Text) = False And txtFBirthDt.Text <> "" Then
        'MsgBox "Not valid date", vbOKOnly + vbInformation
        MsgBox ("Please enter valid date...")
        txtFBirthDt.SetFocus
    End If
    'CalFBirth.Visible = False
End Sub

Private Sub txtIncDate_Click()
        calBirth.Visible = False
        CalJoin.Visible = False
        CalIncriment.Visible = False
        CalLeave.Visible = False
        CalIncriment.Visible = False
        CalRetire.Visible = False
        CalIncriment.Visible = True
End Sub


Private Sub txtIssueDt_Click()
    DtIssue.Visible = True
End Sub

Private Sub txtIncDate_LostFocus()
    If IsDate(txtIncDate.Text) = False And txtIncDate.Text <> "" Then
        MsgBox "Not valid date", vbOKOnly + vbInformation
        txtIncDate.SetFocus
    End If
End Sub

Private Sub txtJoinDate_Click()
        calBirth.Visible = False
        CalJoin.Visible = False
        CalIncriment.Visible = False
        CalLeave.Visible = False
        CalIncriment.Visible = False
        CalRetire.Visible = False
        CalJoin.Visible = True
End Sub

Private Sub txtJoinDate_LostFocus()
    If IsDate(txtJoinDate.Text) = False And txtJoinDate.Text <> "" Then
        MsgBox "Not valid date", vbOKOnly + vbInformation
        txtJoinDate.SetFocus
    End If
End Sub

Private Sub txtLeaveDate_Click()
        calBirth.Visible = False
        CalJoin.Visible = False
        CalIncriment.Visible = False
        CalLeave.Visible = False
        CalIncriment.Visible = False
        CalRetire.Visible = False
        CalLeave.Visible = True
End Sub


Private Sub txtPassDate_Click()
    If CalPass.Visible = True Then
        CalPass.Visible = False
    Else
        CalPass.Visible = True
    End If
End Sub

Private Sub txtPassportExpDt_Click()
    DtDrLicExp.Visible = False
    DtDrLicIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPermitExp.Visible = False
    DtPermitIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPassportExp.Visible = True
End Sub


Private Sub TxtPassportIssueDt_Click()
    DtDrLicExp.Visible = False
    DtDrLicIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPermitExp.Visible = False
    DtPermitIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPassportissue.Visible = True
End Sub


Private Sub txtPermitExpdt_Click()
    DtDrLicExp.Visible = False
    DtDrLicIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPermitExp.Visible = False
    DtPermitIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPermitExp.Visible = True
End Sub


Private Sub txtPermitIssueDt_Click()
    DtDrLicExp.Visible = False
    DtDrLicIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPermitExp.Visible = False
    DtPermitIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPermitIssue.Visible = True
End Sub



Private Sub txtLeaveDate_LostFocus()
    If IsDate(txtLeaveDate.Text) = False And txtLeaveDate.Text <> "" Then
        MsgBox "Not valid date", vbOKOnly + vbInformation
        txtLeaveDate.SetFocus
    End If
End Sub

Private Sub TxtLFaxNO_Change()
    If IsNumeric(TxtLFaxNO.Text) = False Then
        TxtLFaxNO.Text = ""
    End If
End Sub

Private Sub txtLocalTelNo_Change()
    If IsNumeric(txtLocalTelNo.Text) = False Then
        txtLocalTelNo.Text = ""
    End If
End Sub

Private Sub txtLPin_Change()
    If IsNumeric(txtLPin.Text) = False Then
        txtLPin.Text = ""
    End If
End Sub

Private Sub TxtMobile_Change()
    If IsNumeric(TxtMobile.Text) = False Then
        TxtMobile.Text = ""
    End If
End Sub


Private Sub txtNFaxNo_Change()
    If IsNumeric(txtNFaxNo.Text) = False Then
        txtNFaxNo.Text = ""
    End If
End Sub

Private Sub txtNPin_Change()
    If IsNumeric(txtNPin.Text) = False Then
        txtNPin.Text = ""
    End If
End Sub

Private Sub TxtNTelNo_Change()
    If IsNumeric(TxtNTelNo.Text) = False Then
        TxtNTelNo.Text = ""
    End If
End Sub

Private Sub txtQPassDate_Click()
    If CalPass.Visible = True Then
        CalPass.Visible = False
    Else
        CalPass.Visible = True
    End If
End Sub



Private Sub txtQPassDate_LostFocus()
    If IsDate(txtQPassDate.Text) = True And txtQPassDate.Text <> "" Then
    Else
        MsgBox "Not valid date", vbOKOnly + vbInformation
        txtQPassDate.SetFocus
    End If
End Sub

Private Sub txtRetireDate_Click()
        calBirth.Visible = False
        CalJoin.Visible = False
        CalIncriment.Visible = False
        CalLeave.Visible = False
        CalIncriment.Visible = False
        CalRetire.Visible = False
        CalRetire.Visible = True
End Sub



Private Sub txtTodtExp_Click()
    If CalTodateExp.Visible = True Then
        CalTodateExp.Visible = False
    Else
        CalTodateExp.Visible = True
    End If
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Grid.TextMatrix(Grid.RowSel, Grid.ColSel) = TxtValue.Text
End If
End Sub

Private Sub txtVisaExpDt_Click()
    DtDrLicExp.Visible = False
    DtDrLicIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPermitExp.Visible = False
    DtPermitIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtVisaExp.Visible = True
End Sub


 

Private Sub txtVisaIssueDt_Click()
    DtDrLicExp.Visible = False
    DtDrLicIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    DtPermitExp.Visible = False
    DtPermitIssue.Visible = False
    DtPassportExp.Visible = False
    DtPassportissue.Visible = False
    dtVisaIssue.Visible = True
End Sub

 
Private Sub txtRetireDate_LostFocus()
    If IsDate(txtRetireDate.Text) = False And txtRetireDate.Text <> "" Then
        MsgBox "Not valid date", vbOKOnly + vbInformation
        txtRetireDate.SetFocus
    End If
End Sub
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mdatabase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mdatabase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 202 Then  'varchar
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 6 Then 'money
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 5 Then 'float
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 3 Then 'int
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 135 Then 'datetime
                xdatabase.Fields(i) = "01/01/1900"
            ElseIf xdatabase.Fields(i).Type = 131 Then 'numeric
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 201 Then 'text
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 11 Then 'bit
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 2 Then 'smallint
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 17 Then 'TinyInt
                xdatabase.Fields(i) = 0
            End If
        End If
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


Public Function TouchValueGet() As Currency
    Dim mStr As String
    TouchValueGet = Val(Format(FindValue("Select getdate()"), "YYYYMMDDHHMM"))
End Function

Public Function ComboDataSelect(mCombo As ComboBox, mStr As String)
    Dim i As Integer, mFind  As Boolean
    mFind = False
    For i = 0 To mCombo.ListCount - 1
        mCombo.ListIndex = i
        If mCombo.Text = mStr Then
            mFind = True
            Exit For
        End If
    Next
    If mFind = False Then mCombo.ListIndex = -1
End Function

Private Function BlankData()
    txtCompId.Text = ""
    txtFname.Text = ""
    txtCompId.Text = ""
    lblEmpID.Caption = ""
    txtAccNo.Text = ""
    txtBankName.Text = ""
    txtBasic.Text = ""
    txtEmail.Text = ""
    TxtLAdrl1.Text = "": TxtLAdrl2.Text = "": TxtLAdrl3.Text = ""
    TxtNAdrl1.Text = "": TxtNAdrl2.Text = "": TxtNAdrl3.Text = ""
    txtLocalTelNo.Text = "": txtNFaxNo.Text = "": TxtLFaxNO.Text = ""
    TxtNTelNo.Text = ""
  '  ComboDataSelect CmbCBirth, ""
    ComboDataSelect CmbDepartment, ""
    'ComboDataSelect CmbEmpType, ""
    'ComboDataSelect CmbExpCity, ""
    'ComboDataSelect CmbExpCountry, ""
    ComboDataSelect CmbFBirthCountry, ""
    ComboDataSelect CmbGrade, ""
    ComboDataSelect cmblCity, ""
    ComboDataSelect CmbLCountry, ""
    ComboDataSelect CmbLState, ""
    'ComboDataSelect CmbNationality, ""
    ComboDataSelect cmbNcity, ""
    ComboDataSelect CmbNCountry, ""
    ComboDataSelect CmbNState, ""
    ComboDataSelect CmbPost, ""
    ComboDataSelect CmbPaymentmode, ""
    ComboDataSelect CmbPostJoin, ""
    ComboDataSelect CmbPrefix, ""
    'ComboDataSelect CmbPrevNationality, ""
    'ComboDataSelect CmbQCity, ""
    'ComboDataSelect CmbQCountry, ""
    ComboDataSelect CmbRelation, ""
    ComboDataSelect CmbReligion, ""
    ComboDataSelect CmbSalType, ""
    
    GridDocument.Rows = 2
    GridDocument.TextMatrix(1, 1) = "": GridDocument.TextMatrix(1, 2) = "": GridDocument.TextMatrix(1, 3) = "": GridDocument.TextMatrix(1, 4) = "": GridDocument.TextMatrix(1, 4) = ""
    
    
    GridFamily.Rows = 2
    GridFamily.TextMatrix(1, 1) = "": GridFamily.TextMatrix(1, 2) = "": GridFamily.TextMatrix(1, 3) = "": GridFamily.TextMatrix(1, 4) = "": GridFamily.TextMatrix(1, 5) = ""
    'GridFamily.TextMatrix(1, 6) = ""
    
    GridExp.Rows = 2
    GridExp.TextMatrix(1, 1) = "": GridExp.TextMatrix(1, 2) = "": GridExp.TextMatrix(1, 3) = "": GridExp.TextMatrix(1, 4) = "": GridExp.TextMatrix(1, 5) = ""
    GridExp.TextMatrix(1, 6) = ""
    
    GridQualification.Rows = 2
    GridQualification.TextMatrix(1, 1) = "": GridQualification.TextMatrix(1, 2) = "": GridQualification.TextMatrix(1, 3) = "": GridQualification.TextMatrix(1, 4) = "": GridQualification.TextMatrix(1, 5) = ""
    GridQualification.TextMatrix(1, 6) = ""
    
    
End Function
Public Function LoadPictureFromDB(rs As ADODB.Recordset)

    On Error GoTo procNoPicture
     If rs Is Nothing Then
        GoTo procNoPicture
    End If
    
    Set strStream = New ADODB.Stream
    strStream.Type = adTypeBinary
    strStream.Open
    
    strStream.Write rs.Fields("Imagename").Value

    
    strStream.SaveToFile "C:\Temp.bmp", adSaveCreateOverWrite
    Image1.Picture = LoadPicture("C:\Temp.bmp")
    Kill ("C:\Temp.bmp")
    LoadPictureFromDB = True

procExitFunction:
    Exit Function
procNoPicture:
    LoadPictureFromDB = False
    GoTo procExitFunction
End Function

Public Function SavePictureToDB(rs As ADODB.Recordset, _
    sFileName As String)

    On Error GoTo procNoPicture
    Dim oPict As StdPicture
    
    Set oPict = LoadPicture(sFileName)
    
    'Exit Function if this is NOT a picture file
    If oPict Is Nothing Then
        MsgBox "Invalid Picture File!", vbOKOnly, "Oops!"
        SavePictureToDB = False
        GoTo procExitSub
    End If
    
    rs.AddNew
    rs.Fields("Empid") = lblEmpID.Caption
    rs.Fields("Branch") = "HO"
    Set strStream = New ADODB.Stream
    strStream.Type = adTypeBinary
    strStream.Open
    strStream.LoadFromFile sFileName
    rs.Fields("Imagename").Value = strStream.Read
    rs.Update
    Image1.Picture = LoadPicture(sFileName)
    SavePictureToDB = True
    
    

procExitSub:
    Exit Function
procNoPicture:
    SavePictureToDB = False
    GoTo procExitSub
End Function

Private Sub calbasic()
'    txtBasic.Text = Val(TxtAddon7.Text) + Val(TxtAddon8.Text) + Val(TxtAddon9.Text) + Val(TxtAddon10.Text) + Val(txtAddon11.Text) + Val(txtAddon12.Text) + Val(txtAddon13.Text) + Val(txtAddon14.Text) + Val(txtAddon15.Text) + Val(txtAddon16.Text)
End Sub

Private Sub XButton1_Click()
    If CmbLeave.Text = "" Then Exit Sub
    If GridLeave.Rows = 2 And GridLeave.TextMatrix(1, 0) = "" Then
        GridLeave.TextMatrix(1, 0) = CmbLeave.Text
        GridLeave.TextMatrix(1, 1) = FindValue("Select Shortt From Leave Where Leave = '" + CmbLeave.Text + "'")
        GridLeave.TextMatrix(1, 2) = "HO"
        GridLeave.Row = 1
        GridLeave.Col = 7
        Set GridLeave.CellPicture = Picuncheck.Picture
        GridLeave.Row = 1
        GridLeave.Col = 8
        Set GridLeave.CellPicture = Picuncheck.Picture
        GridLeave.Row = 1
        GridLeave.Col = 9
        Set GridLeave.CellPicture = Picuncheck.Picture
    Else
        GridLeave.Rows = GridLeave.Rows + 1
        GridLeave.TextMatrix(GridLeave.Rows - 1, 0) = CmbLeave.Text
        GridLeave.TextMatrix(GridLeave.Rows - 1, 1) = FindValue("Select Shortt From Leave Where Leave = '" + CmbLeave.Text + "'")
        GridLeave.TextMatrix(GridLeave.Rows - 1, 2) = "HO"
        GridLeave.Row = GridLeave.Rows - 1
        GridLeave.Col = 7
        Set GridLeave.CellPicture = Picuncheck.Picture
        GridLeave.Row = GridLeave.Rows - 1
        GridLeave.Col = 8
        Set GridLeave.CellPicture = Picuncheck.Picture
        GridLeave.Row = GridLeave.Rows - 1
        GridLeave.Col = 9
        Set GridLeave.CellPicture = Picuncheck.Picture
        
    End If
End Sub

Private Sub XButton2_Click()
    With FrmFind
        .Tag = "Requisation"
        .Show vbModal
        If .Tag <> "" Then
            txtReq.Text = .Tag
            Dim mRsnew As New ADODB.Recordset
            mRsnew.Open "Select * From Requisation Where Replace(convert(varchar(11),docdate,106),' ','-')+Srl ='" + txtReq.Text + "'  ", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
            If mRsnew.EOF <> True Then
                ComboDataSelect CmbPost, mRsnew!Post
                'ComboDataSelect CmbShift, mRsnew!Shift
                ComboDataSelect CmbDepartment, mRsnew!Department
                CmbPost.Enabled = False
                'CmbShift.Enabled = False
                CmbDepartment.Enabled = False
                
                
                For i = 1 To Grid.Rows - 1
                    If Grid.TextMatrix(i, 2) = "Division" Then
                        Grid.TextMatrix(i, 3) = mRsnew!Division
                    ElseIf Grid.TextMatrix(i, 2) = "Section" Then
                        Grid.TextMatrix(i, 3) = mRsnew!Section
                    ElseIf Grid.TextMatrix(i, 2) = "Shift" Then
                        Grid.TextMatrix(i, 3) = mRsnew!Shift
                    ElseIf Grid.TextMatrix(i, 2) = "Plant" Then
                        Grid.TextMatrix(i, 3) = mRsnew!Plant
                    End If
                Next
                
            End If
            mRsnew.Close
        Else
            txtReq.Text = ""
            CmbPost.Enabled = True
            'CmbShift.Enabled = True
            CmbDepartment.Enabled = True
        End If
    End With
    Unload FrmFind

End Sub
Public Function CheckValidations() As Boolean
    CheckValidations = False
    If Grid.TextMatrix(1, 1) <> "" Then
        With Grid
            Dim i As Integer
            For i = .FixedRows To .Rows - 1
                If .TextMatrix(i, 4) = "S" Then
                    If IsNumeric(.TextMatrix(i, 3)) = False Then
                        MsgBox "Dear " + gUser + ", Only numeric data accept in " + .TextMatrix(i, 1) + " " + .TextMatrix(i, 2), vbOKOnly + vbInformation
                        Exit Function
                    End If
                ElseIf .TextMatrix(i, 4) = "D" Then
                    If IsDate(.TextMatrix(i, 3)) = False Then
                        MsgBox "Dear " + gUser + ", Only Date  data accept in " + .TextMatrix(i, 1) + " " + .TextMatrix(i, 2), vbOKOnly + vbInformation
                        Exit Function
                    End If
                End If
                
                If Grid.TextMatrix(i, 5) = "Y" And Trim(.TextMatrix(i, 3)) = "" Then
                    If IsDate(.TextMatrix(i, 3)) = False Then
                        MsgBox "Dear " + gUser + ", Blank data not allowed in " + .TextMatrix(i, 1) + " " + .TextMatrix(i, 2), vbOKOnly + vbInformation
                        Exit Function
                    End If
                End If
            Next
        End With
    End If
    CheckValidations = True
End Function


