VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "NewDateC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmEmployeeMaster 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9420
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   15180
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
   ScaleHeight     =   9420
   ScaleWidth      =   15180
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
      Left            =   7800
      TabIndex        =   235
      Top             =   600
      Visible         =   0   'False
      Width           =   3375
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   120
      ScaleHeight     =   585
      ScaleWidth      =   14865
      TabIndex        =   164
      Top             =   1070
      Width           =   14895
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
         Left            =   13080
         TabIndex        =   3
         Top             =   120
         Width           =   1695
      End
      Begin VB.TextBox txtFName 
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
         Left            =   3960
         TabIndex        =   2
         Top             =   120
         Width           =   8055
      End
      Begin VB.ComboBox CmbPrefix 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":0000
         Left            =   720
         List            =   "FrmEmployeeMaster1.frx":0007
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   120
         Width           =   855
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Empid"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   12360
         TabIndex        =   167
         Top             =   120
         Width           =   615
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Name of Employee"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   330
         Left            =   1800
         TabIndex        =   166
         Top             =   120
         Width           =   1815
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Title"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   165
         Top             =   120
         Width           =   495
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00AA6D00&
      ForeColor       =   &H80000008&
      Height          =   645
      Left            =   -120
      ScaleHeight     =   615
      ScaleWidth      =   15345
      TabIndex        =   146
      Top             =   -120
      Width           =   15375
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   14760
         TabIndex        =   178
         ToolTipText     =   "Close the Form"
         Top             =   120
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmEmployeeMaster1.frx":0010
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   131744
      End
      Begin VB.Label lblMode 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "View Mode"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   13200
         TabIndex        =   168
         Top             =   225
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Employee Master "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   855
         Left            =   2640
         TabIndex        =   147
         Top             =   120
         Width           =   9135
      End
   End
   Begin VB.PictureBox FrmEmployeeMaster 
      Appearance      =   0  'Flat
      BackColor       =   &H00AA6D00&
      ForeColor       =   &H80000008&
      Height          =   600
      Left            =   -120
      ScaleHeight     =   570
      ScaleWidth      =   15585
      TabIndex        =   85
      Top             =   8865
      Width           =   15615
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   2310
         TabIndex        =   172
         Top             =   30
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "FrmEmployeeMaster1.frx":07CE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1507382
      End
      Begin XButtons.XButton CmdChange 
         Height          =   465
         Left            =   1215
         TabIndex        =   173
         Top             =   30
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Change"
         Picture         =   "FrmEmployeeMaster1.frx":0DFC
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1507382
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   14130
         TabIndex        =   174
         Top             =   30
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "Cance&l"
         Picture         =   "FrmEmployeeMaster1.frx":123E
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1507382
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   13035
         TabIndex        =   175
         Top             =   30
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmEmployeeMaster1.frx":19FC
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1507382
      End
      Begin XButtons.XButton cmdAdd 
         Height          =   465
         Left            =   120
         TabIndex        =   176
         Top             =   30
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Add"
         Picture         =   "FrmEmployeeMaster1.frx":1F4E
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1507382
      End
      Begin XButtons.XButton cmdFind 
         Height          =   465
         Left            =   7440
         TabIndex        =   177
         Top             =   30
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Find"
         Picture         =   "FrmEmployeeMaster1.frx":24C8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1507382
      End
   End
   Begin XButtons.XButton CmdGen 
      Height          =   465
      Left            =   120
      TabIndex        =   189
      Top             =   600
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Personal Info"
      BackColor       =   16777152
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   330978
   End
   Begin XButtons.XButton CmdBasic 
      Height          =   465
      Left            =   1440
      TabIndex        =   190
      Top             =   600
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Official Info"
      BackColor       =   12648384
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   330978
   End
   Begin XButtons.XButton CmdQualification 
      Height          =   465
      Left            =   2760
      TabIndex        =   191
      Top             =   600
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Qualification / Experience"
      BackColor       =   12648384
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   330978
   End
   Begin XButtons.XButton CmdDeduction 
      Height          =   465
      Left            =   5040
      TabIndex        =   192
      Top             =   600
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Addons"
      BackColor       =   12648384
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   330978
   End
   Begin XButtons.XButton XButton1 
      Height          =   345
      Left            =   11280
      TabIndex        =   237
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
      ContainerID     =   330978
   End
   Begin VB.PictureBox PicPersonal 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   7065
      Left            =   120
      ScaleHeight     =   7035
      ScaleWidth      =   14865
      TabIndex        =   99
      Top             =   1680
      Width           =   14895
      Begin VB.ComboBox CmbNState 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":289A
         Left            =   6720
         List            =   "FrmEmployeeMaster1.frx":289C
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   240
         Top             =   3000
         Width           =   3015
      End
      Begin VB.ComboBox CmbLState 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":289E
         Left            =   1680
         List            =   "FrmEmployeeMaster1.frx":28A0
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   239
         Top             =   3000
         Width           =   3015
      End
      Begin VB.TextBox txtDistrict 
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
         TabIndex        =   8
         Top             =   2160
         Width           =   3015
      End
      Begin VB.TextBox txtnDistrict 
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
         TabIndex        =   17
         Top             =   2160
         Width           =   3015
      End
      Begin VB.TextBox CmbnCountry 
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
         TabIndex        =   19
         Text            =   "INDIA"
         Top             =   3435
         Width           =   3015
      End
      Begin VB.TextBox cmbncity 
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
         TabIndex        =   16
         Top             =   1755
         Width           =   3015
      End
      Begin VB.TextBox cmbLCountry 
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
         TabIndex        =   10
         Text            =   "INDIA"
         Top             =   3435
         Width           =   3015
      End
      Begin VB.TextBox cmbLcity 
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
         TabIndex        =   7
         Top             =   1755
         Width           =   3015
      End
      Begin VB.ComboBox CmbCBirth 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":28A2
         Left            =   12240
         List            =   "FrmEmployeeMaster1.frx":28A4
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   27
         Top             =   2550
         Width           =   2415
      End
      Begin VB.ComboBox CmbFBirthCountry 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":28A6
         Left            =   6720
         List            =   "FrmEmployeeMaster1.frx":28A8
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   69
         Top             =   5340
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
         Left            =   12240
         TabIndex        =   68
         Top             =   4890
         Width           =   2415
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
         TabIndex        =   67
         Top             =   4920
         Width           =   3015
      End
      Begin VB.ComboBox CmbRelation 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":28AA
         Left            =   2760
         List            =   "FrmEmployeeMaster1.frx":28C0
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   66
         Top             =   4920
         Width           =   1935
      End
      Begin VB.TextBox TxtPBirth 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   12240
         TabIndex        =   26
         Top             =   2145
         Width           =   2415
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
         TabIndex        =   21
         Top             =   4245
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
         TabIndex        =   4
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
         TabIndex        =   5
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
         TabIndex        =   6
         Top             =   1335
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
         TabIndex        =   13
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
         TabIndex        =   14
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
         TabIndex        =   15
         Top             =   1335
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
         TabIndex        =   9
         Top             =   2560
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
         TabIndex        =   18
         Top             =   2560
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
         TabIndex        =   11
         Top             =   3840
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
         TabIndex        =   20
         Top             =   3840
         Width           =   3015
      End
      Begin VB.Frame FrameGender 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   12240
         TabIndex        =   106
         Top             =   1755
         Width           =   3015
         Begin VB.OptionButton OptMale 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   25
            Top             =   0
            Width           =   975
         End
         Begin VB.OptionButton OptFemale 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   107
            Top             =   0
            Width           =   975
         End
      End
      Begin VB.Frame Frame1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   12240
         TabIndex        =   104
         Top             =   480
         Width           =   3015
         Begin VB.OptionButton OptMarriedNo 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   105
            Top             =   -25
            Width           =   975
         End
         Begin VB.OptionButton OptMarriedYes 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   22
            Top             =   -25
            Width           =   975
         End
      End
      Begin VB.Frame Frame2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   12240
         TabIndex        =   102
         Top             =   900
         Width           =   3015
         Begin VB.OptionButton OptWorking 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Caption         =   "Active"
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
            TabIndex        =   23
            Top             =   0
            Width           =   975
         End
         Begin VB.OptionButton OptLeft 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Caption         =   "In Active"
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
            TabIndex        =   103
            Top             =   0
            Width           =   1215
         End
      End
      Begin VB.Frame Frame4 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   12240
         TabIndex        =   100
         Top             =   1335
         Width           =   3015
         Begin VB.OptionButton OptSeniorYes 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   24
            Top             =   0
            Width           =   975
         End
         Begin VB.OptionButton OptSeniorNo 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   1080
            TabIndex        =   101
            Top             =   0
            Width           =   1215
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
         Left            =   12240
         TabIndex        =   30
         Top             =   3795
         Width           =   2415
      End
      Begin VB.TextBox TxtMobile 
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
         Left            =   12240
         TabIndex        =   29
         Top             =   3360
         Width           =   2415
      End
      Begin VB.ComboBox CmbReligion 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":28F3
         Left            =   12240
         List            =   "FrmEmployeeMaster1.frx":28F5
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Top             =   2955
         Width           =   2415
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
         TabIndex        =   12
         Top             =   4245
         Width           =   3015
      End
      Begin MSFlexGridLib.MSFlexGrid GridFamily 
         Height          =   1215
         Left            =   1560
         TabIndex        =   157
         Top             =   5775
         Width           =   13095
         _ExtentX        =   23098
         _ExtentY        =   2143
         _Version        =   393216
         Cols            =   6
         RowHeightMin    =   300
         BackColor       =   14737632
         BackColorFixed  =   16761024
         BackColorBkg    =   16777215
         AllowBigSelection=   -1  'True
         FocusRect       =   0
         GridLinesFixed  =   1
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   "|  Relation                    |   Name Of Family Member    |    Occupation        |  Date of Birth     |    Country "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin XButtons.XButton cmdRefresh 
         Height          =   270
         Left            =   7080
         TabIndex        =   179
         Top             =   120
         Width           =   2685
         _ExtentX        =   4736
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
         ContainerID     =   1770514
      End
      Begin XButtons.XButton CmdfAdd 
         Height          =   345
         Left            =   12000
         TabIndex        =   180
         Top             =   5340
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "Insert"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1770514
      End
      Begin XButtons.XButton CmdFEdit 
         Height          =   345
         Left            =   12840
         TabIndex        =   181
         Top             =   5340
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "Edit"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1770514
      End
      Begin XButtons.XButton CmdFDel 
         Height          =   345
         Left            =   13680
         TabIndex        =   182
         Top             =   5340
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "Remove"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1770514
      End
      Begin NewDateC.NewDate txtFBirthDt 
         Height          =   330
         Left            =   2760
         TabIndex        =   238
         Top             =   5340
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
      Begin VB.Label Label94 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "District"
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
         Left            =   120
         TabIndex        =   51
         Top             =   2160
         Width           =   1215
      End
      Begin VB.Label Label93 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "District"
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
         TabIndex        =   52
         Top             =   2160
         Width           =   1215
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 3"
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
         Left            =   120
         TabIndex        =   199
         Top             =   1335
         Width           =   1455
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 2"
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
         Left            =   120
         TabIndex        =   198
         Top             =   900
         Width           =   1455
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 1"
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
         Left            =   120
         TabIndex        =   197
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label52 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Country of Birth"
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
         Left            =   10320
         TabIndex        =   196
         Top             =   2550
         Width           =   1575
      End
      Begin VB.Label Label75 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Country of Birth"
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
         TabIndex        =   163
         Top             =   5340
         Width           =   1455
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   10320
         TabIndex        =   162
         Top             =   4890
         Width           =   1455
      End
      Begin VB.Label Label73 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Date of Birth"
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
         Left            =   1560
         TabIndex        =   161
         Top             =   5340
         Width           =   1095
      End
      Begin VB.Label Label71 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Name"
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
         TabIndex        =   160
         Top             =   4890
         Width           =   1335
      End
      Begin VB.Label Label70 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Relation"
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
         Left            =   1560
         TabIndex        =   159
         Top             =   4920
         Width           =   975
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
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   158
         Top             =   4920
         Width           =   1215
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   14895
         Y1              =   4845
         Y2              =   4845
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
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   10320
         TabIndex        =   133
         Top             =   120
         Width           =   2055
      End
      Begin VB.Label Label67 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Place of Birth"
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
         Left            =   10320
         TabIndex        =   132
         Top             =   2145
         Width           =   1575
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "City"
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
         Left            =   120
         TabIndex        =   131
         Top             =   1755
         Width           =   1215
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "State"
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
         Left            =   120
         TabIndex        =   130
         Top             =   3000
         Width           =   1215
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Country"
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
         Left            =   120
         TabIndex        =   129
         Top             =   3510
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
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   128
         Top             =   120
         Width           =   2055
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 1"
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
         TabIndex        =   127
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label11 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 2"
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
         TabIndex        =   126
         Top             =   900
         Width           =   1455
      End
      Begin VB.Label Label12 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address Line 3"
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
         TabIndex        =   125
         Top             =   1335
         Width           =   1455
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "City"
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
         TabIndex        =   124
         Top             =   1755
         Width           =   1215
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "State"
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
         TabIndex        =   123
         Top             =   3030
         Width           =   1215
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Country"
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
         TabIndex        =   122
         Top             =   3435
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
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   5160
         TabIndex        =   121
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
         Left            =   120
         TabIndex        =   120
         Top             =   2560
         Width           =   1215
      End
      Begin VB.Label Label18 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Pin No"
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
         TabIndex        =   119
         Top             =   2635
         Width           =   1215
      End
      Begin VB.Label Label20 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Tel. No."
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
         Left            =   120
         TabIndex        =   118
         Top             =   3840
         Width           =   1095
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fax No."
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
         Left            =   120
         TabIndex        =   117
         Top             =   4245
         Width           =   1095
      End
      Begin VB.Label Label22 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Tel. No."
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
         TabIndex        =   116
         Top             =   3840
         Width           =   1095
      End
      Begin VB.Label Label23 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fax No."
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
         TabIndex        =   115
         Top             =   4245
         Width           =   1095
      End
      Begin VB.Label Label31 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Email Id"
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
         Left            =   10320
         TabIndex        =   114
         Top             =   3795
         Width           =   1095
      End
      Begin VB.Label Label32 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Mobile No."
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
         Left            =   10320
         TabIndex        =   113
         Top             =   3360
         Width           =   1095
      End
      Begin VB.Label Label33 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Religion"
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
         Left            =   10320
         TabIndex        =   112
         Top             =   2955
         Width           =   1095
      End
      Begin VB.Label Label25 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Gender"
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
         Left            =   10320
         TabIndex        =   111
         Top             =   1755
         Width           =   1095
      End
      Begin VB.Label Label26 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Married"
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
         Left            =   10320
         TabIndex        =   110
         Top             =   525
         Width           =   1095
      End
      Begin VB.Label Label27 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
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
         Left            =   10320
         TabIndex        =   109
         Top             =   900
         Width           =   1095
      End
      Begin VB.Label Label30 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Senior Citizen"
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
         Left            =   10320
         TabIndex        =   108
         Top             =   1335
         Width           =   1095
      End
      Begin VB.Shape Shape1 
         Height          =   4845
         Left            =   10080
         Top             =   0
         Width           =   15
      End
      Begin VB.Shape Shape4 
         Height          =   4845
         Left            =   4920
         Top             =   0
         Width           =   15
      End
   End
   Begin VB.PictureBox PicDed 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   7095
      Left            =   120
      ScaleHeight     =   7065
      ScaleWidth      =   14865
      TabIndex        =   169
      Top             =   1680
      Visible         =   0   'False
      Width           =   14895
      Begin VB.Frame Frame5 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   10800
         TabIndex        =   53
         Top             =   840
         Width           =   3015
         Begin VB.OptionButton OptReqYes 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   54
            Top             =   -25
            Width           =   975
         End
         Begin VB.OptionButton OptReqNo 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   55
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
         Left            =   1920
         TabIndex        =   226
         Top             =   4800
         Visible         =   0   'False
         Width           =   2535
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
         Height          =   6135
         Left            =   240
         TabIndex        =   227
         Top             =   600
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   10821
         _Version        =   393216
         Cols            =   5
         RowHeightMin    =   400
         BackColorFixed  =   14737632
         BackColorBkg    =   16777215
         AllowUserResizing=   3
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
         Left            =   10680
         TabIndex        =   56
         Top             =   240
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
         Left            =   240
         TabIndex        =   171
         Top             =   120
         Width           =   1575
      End
   End
   Begin VB.PictureBox PicQualification 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   7095
      Left            =   120
      ScaleHeight     =   7065
      ScaleWidth      =   14865
      TabIndex        =   134
      Top             =   1680
      Visible         =   0   'False
      Width           =   14895
      Begin MSComCtl2.DTPicker txtQPassDate 
         Height          =   375
         Left            =   11160
         TabIndex        =   72
         Top             =   480
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   232062977
         CurrentDate     =   42247
      End
      Begin VB.ComboBox CmbExpCity 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":28F7
         Left            =   6480
         List            =   "FrmEmployeeMaster1.frx":28F9
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   84
         Top             =   4395
         Width           =   2775
      End
      Begin VB.ComboBox CmbExpCountry 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":28FB
         Left            =   1920
         List            =   "FrmEmployeeMaster1.frx":28FD
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   83
         Top             =   4395
         Width           =   2415
      End
      Begin VB.TextBox txtExpPerson 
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
         Left            =   6480
         TabIndex        =   81
         Top             =   4005
         Width           =   2775
      End
      Begin VB.TextBox txtExpSalary 
         Alignment       =   1  'Right Justify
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
         Left            =   1920
         TabIndex        =   80
         Top             =   4005
         Width           =   2415
      End
      Begin VB.TextBox txtECompName 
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
         Left            =   1920
         TabIndex        =   76
         Top             =   3600
         Width           =   2415
      End
      Begin VB.TextBox TxtExpDesi 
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
         Left            =   6480
         TabIndex        =   77
         Top             =   3600
         Width           =   2775
      End
      Begin VB.ComboBox CmbQCountry 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":28FF
         Left            =   6720
         List            =   "FrmEmployeeMaster1.frx":2901
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   74
         Top             =   880
         Width           =   2775
      End
      Begin VB.TextBox txtQGrade 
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
         Left            =   1800
         TabIndex        =   73
         Top             =   880
         Width           =   2175
      End
      Begin VB.TextBox txtQUniversity 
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
         TabIndex        =   71
         Top             =   480
         Width           =   2775
      End
      Begin VB.TextBox txtQDegree 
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
         Left            =   1800
         TabIndex        =   70
         Top             =   480
         Width           =   2175
      End
      Begin VB.ComboBox CmbQCity 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2903
         Left            =   11160
         List            =   "FrmEmployeeMaster1.frx":2905
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   75
         Top             =   880
         Width           =   2775
      End
      Begin VB.TextBox txtexpReason 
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
         Left            =   10920
         TabIndex        =   82
         Top             =   4005
         Width           =   2775
      End
      Begin MSFlexGridLib.MSFlexGrid GridExp 
         Height          =   1695
         Left            =   120
         TabIndex        =   156
         Top             =   4920
         Width           =   14655
         _ExtentX        =   25850
         _ExtentY        =   2990
         _Version        =   393216
         Cols            =   11
         RowHeightMin    =   300
         BackColor       =   14737632
         BackColorFixed  =   16761024
         ForeColorFixed  =   0
         BackColorBkg    =   16777215
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   $"FrmEmployeeMaster1.frx":2907
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSFlexGridLib.MSFlexGrid GridQualification 
         Height          =   1455
         Left            =   120
         TabIndex        =   148
         Top             =   1680
         Width           =   14655
         _ExtentX        =   25850
         _ExtentY        =   2566
         _Version        =   393216
         Cols            =   9
         RowHeightMin    =   300
         BackColor       =   14737632
         ForeColor       =   0
         BackColorFixed  =   16761024
         ForeColorFixed  =   0
         BackColorBkg    =   16777215
         AllowBigSelection=   -1  'True
         GridLinesFixed  =   1
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   $"FrmEmployeeMaster1.frx":2A29
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin XButtons.XButton CmdQInsert 
         Height          =   345
         Left            =   11160
         TabIndex        =   183
         Top             =   1320
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "Insert"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   393954
      End
      Begin XButtons.XButton CmdQEdit 
         Height          =   345
         Left            =   12240
         TabIndex        =   184
         Top             =   1320
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "Edit"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   393954
      End
      Begin XButtons.XButton CmdQRemove 
         Height          =   345
         Left            =   13320
         TabIndex        =   185
         Top             =   1320
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "Remove"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   393954
      End
      Begin XButtons.XButton CmdEInsert 
         Height          =   345
         Left            =   10920
         TabIndex        =   186
         Top             =   4440
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "Insert"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   393954
      End
      Begin XButtons.XButton CmdEEdit 
         Height          =   345
         Left            =   12000
         TabIndex        =   187
         Top             =   4440
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "Edit"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   393954
      End
      Begin XButtons.XButton CmdERemove 
         Height          =   345
         Left            =   13080
         TabIndex        =   188
         Top             =   4440
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "Remove"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   393954
      End
      Begin MSComCtl2.DTPicker txtExpFromDt 
         Height          =   375
         Left            =   10920
         TabIndex        =   78
         Top             =   3600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   232062977
         CurrentDate     =   42247
      End
      Begin MSComCtl2.DTPicker txtExpTodt 
         Height          =   375
         Left            =   13320
         TabIndex        =   79
         Top             =   3600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   232062977
         CurrentDate     =   42247
      End
      Begin VB.Label Label29 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "To Date"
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
         Left            =   12480
         TabIndex        =   155
         Top             =   3600
         Width           =   855
      End
      Begin VB.Label Label91 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "City"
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
         Left            =   4560
         TabIndex        =   154
         Top             =   4395
         Width           =   1095
      End
      Begin VB.Label Label90 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Country"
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
         Left            =   120
         TabIndex        =   153
         Top             =   4440
         Width           =   1335
      End
      Begin VB.Label Label89 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Reason for Leave"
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
         Height          =   375
         Left            =   9480
         TabIndex        =   152
         Top             =   4005
         Width           =   1455
      End
      Begin VB.Label Label88 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Contact Person"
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
         Left            =   4560
         TabIndex        =   151
         Top             =   4005
         Width           =   1455
      End
      Begin VB.Label Label87 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Last Salary"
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
         Left            =   120
         TabIndex        =   150
         Top             =   4005
         Width           =   1455
      End
      Begin VB.Label Label60 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "To Date"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   12480
         TabIndex        =   149
         Top             =   4080
         Width           =   615
      End
      Begin VB.Label Label86 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Company Name"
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
         Left            =   120
         TabIndex        =   145
         Top             =   3600
         Width           =   1455
      End
      Begin VB.Label Label85 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Designation/Job Role"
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
         Left            =   4560
         TabIndex        =   144
         Top             =   3600
         Width           =   1815
      End
      Begin VB.Label Label84 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "From Date"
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
         Left            =   9480
         TabIndex        =   143
         Top             =   3600
         Width           =   1095
      End
      Begin VB.Label Label83 
         BackStyle       =   0  'Transparent
         Caption         =   "Experience :-"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   142
         Top             =   3240
         Width           =   2055
      End
      Begin VB.Label Label82 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "City"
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
         Left            =   9840
         TabIndex        =   141
         Top             =   885
         Width           =   1095
      End
      Begin VB.Label Label81 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Country"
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
         Left            =   4275
         TabIndex        =   140
         Top             =   885
         Width           =   1335
      End
      Begin VB.Label Label80 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Division/Grade/GPA"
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
         Left            =   120
         TabIndex        =   139
         Top             =   880
         Width           =   1695
      End
      Begin VB.Label Label79 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Passed Date"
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
         Left            =   9840
         TabIndex        =   138
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label Label78 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "University/College/Institute"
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
         Left            =   4275
         TabIndex        =   137
         Top             =   480
         Width           =   2295
      End
      Begin VB.Label Label77 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Degree/Diploma"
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
         Left            =   120
         TabIndex        =   136
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label76 
         BackStyle       =   0  'Transparent
         Caption         =   "Qualification :-"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   135
         Top             =   105
         Width           =   2055
      End
   End
   Begin VB.PictureBox PicBasic 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   7065
      Left            =   120
      ScaleHeight     =   7035
      ScaleWidth      =   14865
      TabIndex        =   86
      Top             =   1680
      Width           =   14895
      Begin VB.ComboBox txtHrs 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2AF8
         Left            =   7680
         List            =   "FrmEmployeeMaster1.frx":2B02
         Sorted          =   -1  'True
         TabIndex        =   41
         Text            =   "txtHrs"
         Top             =   1755
         Width           =   1815
      End
      Begin VB.TextBox txtVisa 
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
         Left            =   8760
         TabIndex        =   64
         Top             =   5685
         Width           =   2535
      End
      Begin VB.TextBox txtRate 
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
         Left            =   7680
         TabIndex        =   43
         Top             =   2640
         Width           =   1695
      End
      Begin VB.TextBox txtDays 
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
         Left            =   7680
         TabIndex        =   42
         Top             =   2160
         Width           =   1695
      End
      Begin VB.TextBox TxtEduQualification 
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
         Height          =   315
         Left            =   7680
         TabIndex        =   44
         Top             =   3120
         Width           =   2535
      End
      Begin VB.TextBox txtAccNo 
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
         Left            =   8760
         TabIndex        =   63
         Top             =   5280
         Width           =   2535
      End
      Begin VB.ComboBox CmbPaymentmode 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2B0D
         Left            =   8760
         List            =   "FrmEmployeeMaster1.frx":2B1A
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   65
         Top             =   4320
         Width           =   2055
      End
      Begin VB.ComboBox TxtBankName 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2B37
         Left            =   8760
         List            =   "FrmEmployeeMaster1.frx":2B44
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   4800
         Width           =   5295
      End
      Begin VB.CheckBox ChkPf 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "PF"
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
         Left            =   240
         TabIndex        =   57
         Top             =   4320
         Width           =   1215
      End
      Begin VB.CheckBox ChkESIC 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "ESIC"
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
         Left            =   240
         TabIndex        =   58
         Top             =   4725
         Width           =   1215
      End
      Begin VB.CheckBox ChkTDS 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "TDS"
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
         Left            =   240
         TabIndex        =   59
         Top             =   5115
         Width           =   1215
      End
      Begin VB.CheckBox ChkLWF 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "L.W.F"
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
         Left            =   240
         TabIndex        =   60
         Top             =   5520
         Width           =   1215
      End
      Begin VB.TextBox txtPFNO 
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
         Left            =   1800
         TabIndex        =   220
         Top             =   4320
         Width           =   4695
      End
      Begin VB.TextBox TxtESICNO 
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
         Left            =   1800
         TabIndex        =   219
         Top             =   4725
         Width           =   4695
      End
      Begin VB.TextBox Txttdsno 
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
         Left            =   1800
         TabIndex        =   218
         Top             =   5115
         Width           =   4695
      End
      Begin VB.TextBox txtLWFNO 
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
         Left            =   1800
         TabIndex        =   217
         Top             =   5520
         Width           =   4695
      End
      Begin VB.TextBox txtFPFno 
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
         Left            =   1800
         TabIndex        =   216
         Top             =   5925
         Width           =   4695
      End
      Begin VB.CheckBox ChkFPF 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "F.P.F"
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
         Left            =   240
         TabIndex        =   61
         Top             =   5925
         Width           =   1095
      End
      Begin VB.TextBox txtPtno 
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
         Left            =   1800
         TabIndex        =   215
         Top             =   6360
         Width           =   4695
      End
      Begin VB.CheckBox ChkProf 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Prof Tax"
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
         Left            =   240
         TabIndex        =   62
         Top             =   6360
         Width           =   1095
      End
      Begin VB.Frame Frame3 
         Caption         =   "Frame3"
         Height          =   4215
         Left            =   0
         TabIndex        =   201
         Top             =   7200
         Visible         =   0   'False
         Width           =   15015
         Begin VB.TextBox txtDRemark 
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
            Left            =   11640
            TabIndex        =   204
            Top             =   840
            Width           =   3015
         End
         Begin VB.TextBox txtdocNo 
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
            Left            =   1920
            TabIndex        =   203
            Top             =   840
            Width           =   3015
         End
         Begin MSComCtl2.DTPicker txtDocIssueDt 
            Height          =   375
            Left            =   6240
            TabIndex        =   202
            Top             =   840
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   661
            _Version        =   393216
            Format          =   232062977
            CurrentDate     =   42247
         End
         Begin MSFlexGridLib.MSFlexGrid GridDocument 
            Height          =   2295
            Left            =   120
            TabIndex        =   205
            Top             =   1800
            Width           =   14535
            _ExtentX        =   25638
            _ExtentY        =   4048
            _Version        =   393216
            Cols            =   5
            RowHeightMin    =   300
            BackColor       =   14737632
            BackColorFixed  =   16761024
            BackColorBkg    =   16777215
            AllowUserResizing=   3
            FormatString    =   "|Document No.     |   Issue Date         |     Expiry Date      |       Remarks            "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin XButtons.XButton CmdDInsert 
            Height          =   465
            Left            =   11400
            TabIndex        =   206
            Top             =   1320
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "Insert"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   592034
         End
         Begin XButtons.XButton CmdDEdit 
            Height          =   465
            Left            =   12360
            TabIndex        =   207
            Top             =   1320
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "Edit"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   592034
         End
         Begin XButtons.XButton CmdDRemove 
            Height          =   465
            Left            =   13320
            TabIndex        =   208
            Top             =   1320
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "Remove"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   592034
         End
         Begin MSComCtl2.DTPicker txtDocExpDt 
            Height          =   375
            Left            =   9120
            TabIndex        =   209
            Top             =   840
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   661
            _Version        =   393216
            Format          =   232062977
            CurrentDate     =   42247
         End
         Begin VB.Label Label34 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Document No."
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
            Left            =   120
            TabIndex        =   214
            Top             =   840
            Width           =   1335
         End
         Begin VB.Label Label38 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Issue Date"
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
            TabIndex        =   213
            Top             =   840
            Width           =   1095
         End
         Begin VB.Label Label42 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Expiry Date"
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
            Left            =   7920
            TabIndex        =   212
            Top             =   840
            Width           =   1095
         End
         Begin VB.Label Label35 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Remarks"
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
            Left            =   10800
            TabIndex        =   211
            Top             =   840
            Width           =   1335
         End
         Begin VB.Label Label36 
            BackStyle       =   0  'Transparent
            Caption         =   "Documents :-"
            BeginProperty Font 
               Name            =   "Segoe UI"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   120
            TabIndex        =   210
            Top             =   360
            Width           =   2055
         End
      End
      Begin VB.ComboBox CmbCategory 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2B61
         Left            =   1920
         List            =   "FrmEmployeeMaster1.frx":2B63
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   36
         Top             =   2640
         Width           =   3255
      End
      Begin VB.ComboBox CmbWH1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2B65
         Left            =   1920
         List            =   "FrmEmployeeMaster1.frx":2B81
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   35
         Top             =   2160
         Width           =   3255
      End
      Begin VB.TextBox txtBasic 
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
         Left            =   7680
         TabIndex        =   39
         Top             =   915
         Width           =   1695
      End
      Begin VB.ComboBox CmbShift 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2BCD
         Left            =   7680
         List            =   "FrmEmployeeMaster1.frx":2BCF
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   40
         Top             =   1320
         Width           =   1815
      End
      Begin VB.ComboBox CmbSalType 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2BD1
         Left            =   7680
         List            =   "FrmEmployeeMaster1.frx":2BDE
         Style           =   2  'Dropdown List
         TabIndex        =   38
         Top             =   480
         Width           =   2655
      End
      Begin VB.ComboBox CmbEmpType 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2BFA
         Left            =   1920
         List            =   "FrmEmployeeMaster1.frx":2C0A
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   3195
         Visible         =   0   'False
         Width           =   3255
      End
      Begin VB.ComboBox CmbGrade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2C3A
         Left            =   1935
         List            =   "FrmEmployeeMaster1.frx":2C3C
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   34
         Top             =   1755
         Width           =   3255
      End
      Begin VB.ComboBox CmbPost 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2C3E
         Left            =   1935
         List            =   "FrmEmployeeMaster1.frx":2C40
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   33
         Top             =   1320
         Width           =   3255
      End
      Begin VB.ComboBox CmbPostJoin 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2C42
         Left            =   1935
         List            =   "FrmEmployeeMaster1.frx":2C44
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   32
         Top             =   915
         Width           =   3255
      End
      Begin VB.ComboBox CmbDepartment 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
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
         ItemData        =   "FrmEmployeeMaster1.frx":2C46
         Left            =   1935
         List            =   "FrmEmployeeMaster1.frx":2C48
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   31
         Top             =   480
         Width           =   3255
      End
      Begin NewDateC.NewDate txtBirthdate 
         Height          =   330
         Left            =   12600
         TabIndex        =   45
         Top             =   360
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
      Begin NewDateC.NewDate txtJoinDate 
         Height          =   330
         Left            =   12600
         TabIndex        =   46
         Top             =   840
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
      Begin NewDateC.NewDate txtConfDate 
         Height          =   330
         Left            =   12600
         TabIndex        =   47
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
         Left            =   12600
         TabIndex        =   48
         Top             =   1800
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
         Left            =   12600
         TabIndex        =   49
         Top             =   2280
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
         Left            =   12600
         TabIndex        =   50
         Top             =   2760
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
      Begin VB.Label Label68 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Adhaar No"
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
         Left            =   6960
         TabIndex        =   234
         Top             =   5685
         Width           =   1335
      End
      Begin VB.Label Label66 
         BackStyle       =   0  'Transparent
         Caption         =   "Salary Info :-"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   5400
         TabIndex        =   233
         Top             =   120
         Width           =   2055
      End
      Begin VB.Label Label61 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Rate/Hour"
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
         Left            =   5400
         TabIndex        =   232
         Top             =   2640
         Width           =   1335
      End
      Begin VB.Label Label59 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Normal Days/Period "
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
         Left            =   5400
         TabIndex        =   231
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label Label58 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Normal Hrs/Day "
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
         Left            =   5400
         TabIndex        =   230
         Top             =   1755
         Width           =   1335
      End
      Begin VB.Label Label46 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Confirmation Date"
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
         Left            =   10800
         TabIndex        =   229
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Label41 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Edu. Qualification"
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
         Left            =   5400
         TabIndex        =   228
         Top             =   3120
         Width           =   1455
      End
      Begin VB.Label Label39 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "A/C No"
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
         Left            =   6960
         TabIndex        =   225
         Top             =   5280
         Width           =   1335
      End
      Begin VB.Label Label37 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Bank Name"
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
         Left            =   6960
         TabIndex        =   224
         Top             =   4800
         Width           =   1215
      End
      Begin VB.Label Label65 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Mode Of Payment"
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
         Left            =   6960
         TabIndex        =   223
         Top             =   4320
         Width           =   1575
      End
      Begin VB.Label Label44 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Deductions :"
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
         Left            =   240
         TabIndex        =   222
         Top             =   3840
         Width           =   1815
      End
      Begin VB.Label Label43 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Bank Details :"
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
         Left            =   6960
         TabIndex        =   221
         Top             =   3840
         Width           =   4575
      End
      Begin VB.Label Label62 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Category"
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
         Left            =   120
         TabIndex        =   200
         Top             =   2640
         Width           =   1575
      End
      Begin VB.Label Label92 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Week Off"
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
         Left            =   120
         TabIndex        =   195
         Top             =   2160
         Width           =   1575
      End
      Begin VB.Label Label40 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Consider Basic as Monthly "
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   5400
         TabIndex        =   194
         Top             =   915
         Width           =   2175
      End
      Begin VB.Label Label45 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Shift "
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
         Left            =   5400
         TabIndex        =   193
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label Label51 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Last Incriment Date"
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
         Left            =   10800
         TabIndex        =   98
         Top             =   2760
         Width           =   1575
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
         Left            =   10800
         TabIndex        =   97
         Top             =   2280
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
         Left            =   10800
         TabIndex        =   96
         Top             =   1800
         Width           =   1335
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
         Left            =   10800
         TabIndex        =   95
         Top             =   840
         Width           =   1335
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
         Left            =   10800
         TabIndex        =   94
         Top             =   360
         Width           =   1335
      End
      Begin VB.Shape Shape6 
         Height          =   3615
         Left            =   10560
         Top             =   0
         Width           =   15
      End
      Begin VB.Shape Shape5 
         Height          =   3615
         Left            =   5280
         Top             =   0
         Width           =   15
      End
      Begin VB.Label Label64 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Employment Type"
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
         Left            =   120
         TabIndex        =   93
         Top             =   3195
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label Label63 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Salary Type"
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
         Left            =   5400
         TabIndex        =   92
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label57 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Grade"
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
         Left            =   135
         TabIndex        =   91
         Top             =   1755
         Width           =   1575
      End
      Begin VB.Label Label56 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Designation (Current)"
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
         Height          =   495
         Left            =   135
         TabIndex        =   90
         Top             =   1320
         Width           =   1935
      End
      Begin VB.Label Label55 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Designation (Joined)"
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
         Height          =   375
         Left            =   135
         TabIndex        =   89
         Top             =   915
         Width           =   1695
      End
      Begin VB.Label Label54 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Department"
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
         Left            =   135
         TabIndex        =   88
         Top             =   480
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
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   135
         TabIndex        =   87
         Top             =   120
         Width           =   2055
      End
      Begin VB.Line Line2 
         X1              =   -120
         X2              =   14880
         Y1              =   3600
         Y2              =   3600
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
      Left            =   6120
      TabIndex        =   236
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
         Name            =   "Tahoma"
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
      TabIndex        =   170
      Top             =   720
      Width           =   1095
   End
End
Attribute VB_Name = "FrmEmployeeMaster"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public gBranch As String


Private Sub ChkESIC_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub ChkFPF_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub ChkLWF_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub ChkPf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
    
End Sub

Private Sub ChkProf_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub ChkTDS_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub cmbAddon_KeyPress(KeyAscii As Integer)
    'If KeyAscii = 13 Then SendKeys "{Tab}"
    If KeyAscii = 13 Then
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

Private Sub cmbAddon_LostFocus()
    cmbAddon.Visible = False
End Sub
Private Sub CmbCategory_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbCBirth_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbDepartment_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbEmpType_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbGrade_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub cmbLcity_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub cmbLCountry_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub cmblState_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub cmbncity_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbnCountry_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbNState_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbPaymentmode_Change()
    If CmbPaymentmode.Text <> "Cash" Then
        txtAccNo.Visible = True
        TxtBankName.Visible = True
    Else
        txtAccNo.Visible = False
        TxtBankName.Visible = False
    End If
End Sub

Private Sub CmbPaymentmode_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbPost_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbPostJoin_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbReligion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbSalType_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbShift_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbShift_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub CmbWH1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub cmdAdd_Click()
    CmdChange.Enabled = False
    cmdDelete.Enabled = False
    cmdFind.Enabled = False
    cmdSave.Enabled = True
    PicBasic.Enabled = True
    PicDed.Enabled = True
    PicPersonal.Enabled = True
    PicQualification.Enabled = True
    txtFName.Enabled = True
    txtCompId.Enabled = True
    CmbPrefix.Enabled = True
    LblMode.Caption = "Add Mode"
    XButton1.Enabled = True
    txtAccNo.Text = ""
    ComboDataSelect TxtBankName, ""
    txtBasic.Text = ""
    txtReq.Text = ""
    'txtBirthDate.Text = ""
    txtCompId.Text = ""
    OptReqYes.Value = True
    'txtDocExpDt.Text = ""
    'txtDocIssueDt.Text = ""
    txtRate.Text = ""
    txtdocNo.Text = ""
    txtDRemark.Text = ""
    txtECompName.Text = ""
    txtEmail.Text = ""
    TxtExpDesi.Text = ""
    'txtExpFromDt.Text = ""
    txtExpPerson.Text = ""
    txtexpReason.Text = ""
    txtExpSalary.Text = ""
    'txtExpTodt.Text = ""
    txtFamilyName.Text = ""
    txtFBirthDt.Text = ""
    txtFName.Text = ""
    TxtfOccupation.Text = ""
    'txtIncDate.Text = ""
    'txtJoinDate.Text = ""
    TxtLAdrl1.Text = "": TxtLAdrl2.Text = "": TxtLAdrl3.Text = ""
    TxtNAdrl1.Text = "": TxtNAdrl2.Text = "": TxtNAdrl3.Text = ""
    'txtLeaveDate.Text = ""
    TxtLFaxNO.Text = ""
    txtLocalTelNo.Text = ""
    txtLPin.Text = ""
    TxtMobile.Text = ""
    txtNFaxNo.Text = ""
    txtNPin.Text = ""
    TxtNTelNo.Text = ""
    TxtPBirth.Text = ""
    txtQDegree.Text = ""
    'txtRetireDate.Text = ""
    txtDays.Text = 26
    txtVisa.Text = ""
    CmbPrefix.Text = "Mr."
    CmbPost.Enabled = True
    CmbShift.Enabled = True
    CmbDepartment.Enabled = True
                
    
    
    GridDocument.Clear: GridDocument.Rows = 2: GridDocument.FormatString = "|Document No.     |   Issue Date         |     Expiry Date      |       Remarks            "
    GridFamily.Clear: GridFamily.Rows = 2: GridFamily.FormatString = "|  Relation                    |   Name Of Family Member    |    Occupation        |  Date of Birth     |    Country "
    GridQualification.Clear: GridQualification.Rows = 2: GridQualification.FormatString = "|                                            Degree                 |       University/College                        | Passed Date    | Grade/Division |  Country                |  State                |"
    GridExp.Clear: GridExp.Rows = 2: GridExp.FormatString = "|Company Name                                     | Designation                 | From Date         | To Date                   |          Last Salary            |      Contact Person         |   Reason For Leave      |     Country                        |  City                       |"
    
    
    ComboDataSelect CmbCBirth, "": ComboDataSelect CmbDepartment, ""
    ComboDataSelect CmbEmpType, "": ComboDataSelect CmbExpCity, ""
    ComboDataSelect CmbFBirthCountry, "": ComboDataSelect CmbExpCountry, ""
    ComboDataSelect CmbGrade, "":  cmbLcity.Text = ""
    ComboDataSelect CmbLState, "":  cmbLCountry.Text = ""
    cmbncity.Text = "": CmbnCountry.Text = ""
    ComboDataSelect CmbNState, "": ComboDataSelect CmbPaymentmode, ""
    ComboDataSelect CmbPostJoin, "": ComboDataSelect CmbPost, ""
    ComboDataSelect CmbPrefix, "Mr.": ComboDataSelect CmbQCity, ""
    ComboDataSelect CmbQCountry, "": ComboDataSelect CmbRelation, ""
    ComboDataSelect CmbReligion, "": ComboDataSelect CmbSalType, ""
    ComboDataSelect CmbWH1, "(None)"
    ComboDataSelect CmbCategory, ""
    ComboDataSelect CmbShift, ""
    txtHrs.Text = ""
    
    LblEmpid.Caption = FindValue("Select isnull(max(Empid),'') From Employee")
            If (Val(LblEmpid.Caption) + 1) > 99999 And (Val(LblEmpid.Caption) + 1) < 1000000 Then LblEmpid.Caption = Trim(Str(Val(LblEmpid.Caption) + 1))
            If (Val(LblEmpid.Caption) + 1) > 9999 And (Val(LblEmpid.Caption) + 1) < 100000 Then LblEmpid.Caption = "1" + Trim(Str(Val(LblEmpid.Caption) + 1))
            If (Val(LblEmpid.Caption) + 1) > 999 And (Val(LblEmpid.Caption) + 1) < 10000 Then LblEmpid.Caption = "10" + Trim(Str(Val(LblEmpid.Caption) + 1))
            If (Val(LblEmpid.Caption) + 1) > 99 And (Val(LblEmpid.Caption) + 1) < 1000 Then LblEmpid.Caption = "100" + Trim(Str(Val(LblEmpid.Caption) + 1))
            If (Val(LblEmpid.Caption) + 1) > 9 And (Val(LblEmpid.Caption) + 1) < 100 Then LblEmpid.Caption = "1000" + Trim(Str(Val(LblEmpid.Caption) + 1))
            If (Val(LblEmpid.Caption) + 1) < 10 Then LblEmpid.Caption = "00000" + Trim(Str(Val(LblEmpid.Caption) + 1))
    txtCompId.Text = LblEmpid.Caption
    SetData
End Sub

Private Sub CmdBasic_Click()
    If PicBasic.Visible = True Then
        PicBasic.Visible = False
        CmdBasic.BackColor = vbWhite
    Else
        PicBasic.Visible = True
        PicPersonal.Visible = False
        CmdBasic.BackColor = &HFFFFC0
        CmdGen.BackColor = vbWhite
        PicQualification.Visible = False
        CmdQualification.BackColor = vbWhite
        PicDed.Visible = False
        CmdDeduction.BackColor = vbWhite
        'If PicBasic.Enabled = True Then 'CmbDepartment.SetFocus
    End If
End Sub

Private Sub cmdCancel_Click()
    cmdAdd_Click
    cmdSave.Enabled = False
    LblMode.Caption = ""
    LblEmpid.Caption = ""
    cmdFind.Enabled = True
End Sub

Private Sub cmdChange_Click()
    cmdSave.Enabled = True
    LblMode.Caption = "Edit Mode"
    PicBasic.Enabled = True
    PicDed.Enabled = True
    PicPersonal.Enabled = True
    PicQualification.Enabled = True
    txtFName.Enabled = True
    txtCompId.Enabled = True
    CmbPrefix.Enabled = True
    CmdChange.Enabled = False
    cmdDelete.Enabled = False
    cmdFind.Enabled = False
    cmdAdd.Enabled = False
    CmbPost.Enabled = True
    CmbShift.Enabled = True
    CmbDepartment.Enabled = True
    'lblMode.Caption = "Add Mode"
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdExit_Click()
    Unload FrmEmployeeMaster
End Sub
Private Sub CmdFamily_Click()
    If PicFamily.Visible = True Then
        PicFamily.Visible = False
        'CmdFamily.BackColor = &H00AA6D00&
    Else
        PicFamily.Visible = True
        PicBasic.Visible = False
        'CmdGen.BackColor = &H00AA6D00&
        'CmdBasic.BackColor = &H00AA6D00&
        'CmdFamily.BackColor = &H00FFFFC0&
        PicPersonal.Visible = False
        PicQualification.Visible = False
        'CmdQualification.BackColor = &H00AA6D00&
    End If
End Sub
Private Sub CmdDEdit_Click()
    Dim mRow As Integer
    mRow = GridDocument.RowSel
    txtdocNo.Text = GridDocument.TextMatrix(mRow, 1)
    txtDocIssueDt.Value = GridDocument.TextMatrix(mRow, 2)
    txtDocExpDt.Value = GridDocument.TextMatrix(mRow, 3)
    txtDRemark.Text = GridDocument.TextMatrix(mRow, 4)
End Sub
Private Sub CmdDeduction_Click()
    If PicDed.Visible = True Then
        PicDed.Visible = False
        CmdDeduction.BackColor = vbWhite
    Else
        PicDed.Visible = True
        PicBasic.Visible = False
        PicPersonal.Visible = False
        PicQualification.Visible = False
        CmdDeduction.BackColor = &HFFFFC0
        CmdQualification.BackColor = vbWhite
        CmdGen.BackColor = vbWhite
    End If
End Sub

Private Sub cmdDelete_Click()
    LblMode.Caption = "Delete Mode"
    CmdChange.Enabled = False
    cmdDelete.Enabled = False
    cmdFind.Enabled = False
    cmdAdd.Enabled = False
    If MsgBox("Are you sure want to Delete ?", vbYesNo) = vbYes Then
        If FindValue("Select isnull(Empid,'') From Monthly Where Empid = '" + LblEmpid.Caption + "'") <> "" Then
            MsgBox "Salary Generated, Can't delete Employee", vbCritical
            LblMode.Caption = "View Mode"
            Exit Sub
        Else
            If txtFName.Text <> "" Then
                Xmain.gsDbDbf.Execute "Delete From Employee Where Branch = '" + gBranch + "' And EmpId = '" + LblEmpid.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From EmpAllowdeduct Where Branch = '" + gBranch + "' And EmpId = '" + LblEmpid.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From Addon@E Where Branch = '" + gBranch + "' And Code = '" + LblEmpid.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From EmpFamily Where Branch = '" + gBranch + "' And EmpCode = '" + LblEmpid.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From EmpAddress Where Branch = '" + gBranch + "' And EmpId = '" + LblEmpid.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From Documents Where Branch = '" + gBranch + "' And EmpId = '" + LblEmpid.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From Experience Where Branch = '" + gBranch + "' And EmpId = '" + LblEmpid.Caption + "'"
                Xmain.gsDbDbf.Execute "Delete From Qualification Where Branch = '" + gBranch + "' And EmpId = '" + LblEmpid.Caption + "'"
            Else
                MsgBox "Nothing to Delete"
            End If
        End If
    Else
        LblMode.Caption = "View Mode"
    End If
    BlankData
    CmdChange.Enabled = True
    cmdDelete.Enabled = True
    cmdFind.Enabled = True
    cmdAdd.Enabled = True
End Sub

Private Sub CmdDInsert_Click()
    If GridDocument.Rows = 1 Then GridDocument.Rows = GridDocument.Rows + 1
    If GridDocument.Rows >= 2 And GridDocument.TextMatrix(1, 1) <> "" Then GridDocument.Rows = GridDocument.Rows + 1
    Dim i As Integer
    i = GridDocument.Rows
    GridDocument.Cols = 5
    GridDocument.TextMatrix(i - 1, 1) = txtdocNo.Text
    GridDocument.TextMatrix(i - 1, 2) = txtDocIssueDt.Value
    GridDocument.TextMatrix(i - 1, 3) = txtDocExpDt.Value
    GridDocument.TextMatrix(i - 1, 4) = txtDRemark.Text
    
    txtdocNo.Text = "":   txtDRemark.Text = ""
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

Private Sub CmdEdit_Click()

End Sub

Private Sub CmdEEdit_Click()
    Dim mRow As Integer
    mRow = GridExp.RowSel
    txtECompName.Text = GridExp.TextMatrix(mRow, 1)
    TxtExpDesi.Text = GridExp.TextMatrix(mRow, 2)
    txtExpFromDt.Value = GridExp.TextMatrix(mRow, 3)
    txtExpTodt.Value = GridExp.TextMatrix(mRow, 4)
    txtExpSalary.Text = GridExp.TextMatrix(mRow, 5)
    txtExpPerson.Text = GridExp.TextMatrix(mRow, 6)
    txtexpReason.Text = GridExp.TextMatrix(mRow, 7)
    ComboDataSelect CmbExpCountry, GridExp.TextMatrix(mRow, 8)
  ComboDataSelect CmbExpCity, GridExp.TextMatrix(mRow, 9)
End Sub

Private Sub CmdEInsert_Click()
    If GridExp.Rows = 1 Or GridExp.Rows = 0 Then GridExp.Rows = 2
    If GridExp.Rows = 1 Then GridExp.Rows = 2
    If GridExp.Rows > 2 Then GridExp.Rows = GridExp.Rows + 1
    Dim i As Integer
    i = GridExp.Rows
    GridExp.Cols = 10
    GridExp.TextMatrix(i - 1, 1) = txtECompName.Text
    GridExp.TextMatrix(i - 1, 2) = TxtExpDesi.Text
    GridExp.TextMatrix(i - 1, 3) = txtExpFromDt.Value
    GridExp.TextMatrix(i - 1, 4) = txtExpTodt.Value
    GridExp.TextMatrix(i - 1, 5) = txtExpSalary.Text
    GridExp.TextMatrix(i - 1, 6) = txtExpPerson.Text
    GridExp.TextMatrix(i - 1, 7) = txtexpReason.Text
    GridExp.TextMatrix(i - 1, 8) = CmbExpCountry.Text
    GridExp.TextMatrix(i - 1, 9) = CmbExpCity.Text
    
    txtECompName.Text = "": TxtExpDesi.Text = "": 'txtExpFromDt.Text = ""
     txtExpSalary.Text = "": txtExpPerson.Text = ""
    txtexpReason.Text = ""
    ComboDataSelect CmbExpCountry, ""
    ComboDataSelect CmbExpCity, ""
        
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

Private Sub cmdFind_Click()
    With FrmFindEmp
        .Tag = "EmpMaster"
        .Show vbModal
        Dim savedpointer As String
            savedpointer = Screen.MousePointer
            
        If .Tag <> "" And .Label12.Caption <> "Executive Selection" Then
            Screen.MousePointer = 11
            
            Dim mRecordSet As New ADODB.Recordset, mstr As String
            mstr = "Select  Employee.Empid as ID,* From Employee Left Outer Join EmpAddress On Employee.Branch = EmpAddress.Branch And Employee.Empid = EmpAddress.Empid Left Outer Join Addon@E On Employee.Branch = Addon@E.Branch And Employee.Empid = addon@E.Code " _
                  & " Where Employee.Branch = '" + gBranch + "' And Employee.Empid ='" + FrmFindEmp.mCode + "'"
                
            mRecordSet.Open mstr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                
            If mRecordSet.EOF <> True Then
                    txtFName.Text = IIf(IsNull(mRecordSet!Name) = True, "", mRecordSet!Name)
                    txtCompId.Text = IIf(IsNull(mRecordSet!EmpCompid) = True, "", mRecordSet!EmpCompid)
                    txtAccNo.Text = IIf(IsNull(mRecordSet!Accno) = True, "", mRecordSet!Accno)
                    txtDays.Text = IIf(IsNull(mRecordSet!Daysperperiod) = True, "", mRecordSet!Daysperperiod)
                    txtHrs.Text = IIf(IsNull(mRecordSet!HrsPerDay) = True, "", mRecordSet!HrsPerDay)
                    txtRate.Text = IIf(IsNull(mRecordSet!Ratehour) = True, "", mRecordSet!Ratehour)
                    txtVisa.Text = IIf(IsNull(mRecordSet!Visano) = True, "", mRecordSet!Visano)
                    
                    OptReqYes.Value = True
                    ComboDataSelect CmbCategory, CStr(FindValue("Select Category From EmpCategory Where Branch ='" + gBranch + "' And Cateno ='" + mRecordSet!cateno + "'"))
            
                    txtReq.Text = CStr(FindValue("Select isnull(ReqNo,'') From EmpReq Where Branch = '" + gBranch + "'  And empid = '" + mRecordSet!ID + "'"))
            
                    If IsNull(mRecordSet!Bank) = True Then
                        ComboDataSelect TxtBankName, ""
                    Else
                        'ComboDataSelect TxtBankName, FindValue("Select Name From Master Where BRanch = '" + FrmPassWord.gBranch + "' And Code = '" + mRecordset!BKCode + "'")
                    End If
                    
                    If IsNull(mRecordSet!Shift) = True Then
                        ComboDataSelect CmbShift, ""
                    Else
                        ComboDataSelect CmbShift, CStr(FindValue("Select isnull(Name,'') From Shift Where Branch  ='" + gBranch + "' And Code = '" + mRecordSet!Shift + "'"))
                    End If
                    CmbPrefix.ListIndex = mRecordSet!Prefix
                    LblEmpid.Caption = mRecordSet!ID
                    ComboDataSelect CmbWH1, CStr(IIf(IsNull(mRecordSet!WKholi1) = True, "", mRecordSet!WKholi1))
                        
                    If IsNull(mRecordSet!Empid) = False Then
                        TxtEduQualification.Text = IIf(IsNull(mRecordSet!EduQuali) = True, "", mRecordSet!EduQuali)
                        Txttdsno.Text = IIf(IsNull(mRecordSet!Pan) = True, "", mRecordSet!Pan) 'mRecordSet!Pan
                        txtPFNO.Text = IIf(IsNull(mRecordSet!PFNO) = True, "", mRecordSet!PFNO) 'mRecordSet!PFNO
                        TxtESICNO.Text = IIf(IsNull(mRecordSet!EsicNo) = True, "", mRecordSet!EsicNo) 'mRecordSet!EsicNo
                        txtLWFNO.Text = IIf(IsNull(mRecordSet!LWFNo) = True, "", mRecordSet!LWFNo) 'mRecordSet!LWFNo
                        txtFPFno.Text = IIf(IsNull(mRecordSet!fpfno) = True, "", mRecordSet!fpfno) ' mRecordSet!fpfno
                        txtPtno.Text = IIf(IsNull(mRecordSet!Ptno) = True, "", mRecordSet!Ptno) 'mRecordSet!Ptno
                        
                        If mRecordSet!pfappl = 1 Then
                            ChkPf.Value = 1
                        Else
                            ChkPf.Value = 0
                        End If
                        If mRecordSet!ESICappl = 1 Then
                            ChkESIC.Value = 1
                        Else
                            ChkESIC.Value = 0
                        End If
                        If mRecordSet!tdsappl = 1 Then
                            ChkTDS.Value = 1
                        Else
                            ChkTDS.Value = 0
                        End If
                        If mRecordSet!LWFappl = 1 Then
                            ChkLWF.Value = 1
                        Else
                            ChkLWF.Value = 0
                        End If
                        If mRecordSet!fpfappl = 1 Then
                            ChkFPF.Value = 1
                        Else
                            ChkFPF.Value = 0
                        End If
                        If mRecordSet!ProfAppl = 1 Then
                            ChkProf.Value = 1
                        Else
                            ChkProf.Value = 0
                        End If
                        
                        txtBasic.Text = IIf(IsNull(mRecordSet!Basic) = True, "", mRecordSet!Basic) 'mRecordSet!Basic
                        TxtLAdrl1.Text = IIf(IsNull(mRecordSet!add1) = True, "", mRecordSet!add1) ' mRecordSet!Add1
                        TxtLAdrl2.Text = IIf(IsNull(mRecordSet!add2) = True, "", mRecordSet!add2) ' mRecordSet!Add2
                        TxtLAdrl3.Text = IIf(IsNull(mRecordSet!add3) = True, "", mRecordSet!add3) 'mRecordSet!Add3
                        TxtNAdrl1.Text = IIf(IsNull(mRecordSet!nadd1) = True, "", mRecordSet!nadd1) ' mRecordSet!nAdd1
                        TxtNAdrl2.Text = IIf(IsNull(mRecordSet!nadd2) = True, "", mRecordSet!nadd2) 'mRecordSet!nAdd2
                        TxtNAdrl3.Text = IIf(IsNull(mRecordSet!nadd3) = True, "", mRecordSet!nadd3) 'mRecordSet!nAdd3
                        txtLPin.Text = IIf(IsNull(mRecordSet!pin) = True, "", mRecordSet!pin) 'mRecordSet!Pin
                        txtNPin.Text = IIf(IsNull(mRecordSet!npin) = True, "", mRecordSet!npin) 'mRecordSet!nPin
                        txtLocalTelNo.Text = IIf(IsNull(mRecordSet!tel1) = True, "", mRecordSet!tel1) ' mRecordSet!Tel1
                        TxtNTelNo.Text = IIf(IsNull(mRecordSet!ntel1) = True, "", mRecordSet!ntel1) 'mRecordSet!nTel1
                        TxtLFaxNO.Text = IIf(IsNull(mRecordSet!Fax1) = True, "", mRecordSet!Fax1) 'mRecordSet!Fax1
                        txtNFaxNo.Text = IIf(IsNull(mRecordSet!nFax1) = True, "", mRecordSet!nFax1) 'mRecordSet!nFax1
                        TxtPBirth.Text = IIf(IsNull(mRecordSet!BirthPlace) = True, "", mRecordSet!BirthPlace) 'mRecordSet!BirthPlace
                        txtDistrict.Text = IIf(IsNull(mRecordSet!District) = True, "", mRecordSet!District) ' mRecordSet!District
                        txtnDistrict.Text = IIf(IsNull(mRecordSet!nDistrict) = True, "", mRecordSet!nDistrict) ' mRecordSet!District
                        ComboDataSelect CmbCBirth, IIf(IsNull(mRecordSet!BirthCountry) = True, "", mRecordSet!BirthCountry) 'mRecordSet!BirthCountry
                        'On Error Resume Next
                        CmbPaymentmode.ListIndex = mRecordSet!PayMode
                        
                        If mRecordSet!Emptype = 0 Then
                            ComboDataSelect CmbSalType, "Daily"
                        ElseIf mRecordSet!Emptype = 1 Then
                            ComboDataSelect CmbSalType, "Monthly"
                        ElseIf mRecordSet!Emptype = 2 Then
                            ComboDataSelect CmbSalType, "Hourly"
                        End If
                        
                        ComboDataSelect CmbReligion, CStr(FindValue("Select isnull(Name,'') From Religion Where Branch = '" + gBranch + "' And Code ='" + mRecordSet!ReligionNo + "'"))
                        
                        txtLocalTelNo.Text = mRecordSet!tel1
                    End If
                    
                    If IsNull(mRecordSet!Mobileno) = True Then
                        TxtMobile.Text = ""
                    Else
                        TxtMobile.Text = mRecordSet!Mobileno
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
                    If mRecordSet!SeniorCitizen = True Then
                        OptSeniorYes.Value = True
                    Else
                        OptSeniorNo.Value = True
                    End If
                    
                    
                    
                    
                    txtJoinDate.Text = IIf(mRecordSet!DOJ = "1900-01-01 00:00:00.000", "", mRecordSet!DOJ)
                    txtLeaveDate.Text = IIf(mRecordSet!DOL = "1900-01-01 00:00:00.000", "", mRecordSet!DOL)
                    txtIncDate.Text = IIf(mRecordSet!DOI = "1900-01-01 00:00:00.000", "", mRecordSet!DOI)
                    txtBirthdate.Text = IIf(mRecordSet!DOB = "1900-01-01 00:00:00.000", "", mRecordSet!DOB)
                    txtRetireDate.Text = IIf(mRecordSet!DOR = "1900-01-01 00:00:00.000", "", mRecordSet!DOR)
                    txtConfDate.Text = IIf(mRecordSet!DOc = "1900-01-01 00:00:00.000", "", mRecordSet!DOc)
                    If IsNull(mRecordSet!Empid) = False Then
                        cmbLcity.Text = mRecordSet!City
                        cmbncity.Text = mRecordSet!nCity
                        ComboDataSelect CmbLState, mRecordSet!State
                        ComboDataSelect CmbNState, mRecordSet!nState
                        cmbLCountry.Text = FindValuenTfatSet("Select Name From TfatCountry Where Code = '" + mRecordSet!CountryNo + "'")
                        CmbnCountry.Text = FindValuenTfatSet("Select Name From TfatCountry Where Code = '" + mRecordSet!nCountryNo + "'")
                    End If
                    
                    ComboDataSelect CmbPost, FindValue("Select isnull(Name,'') From Post Where Post.Code = '" + mRecordSet!Postno + "' And Post.Branch = '" + gBranch + "' ")
                    ComboDataSelect CmbPostJoin, FindValue("Select  isnull(Name,'') From Post Where Post.Code = '" + mRecordSet!PostNoJoin + "' And Post.Branch = '" + gBranch + "' ")
                    ComboDataSelect CmbDepartment, FindValue("Select  isnull(Name,'') From Dept Where Dept.Code = '" + mRecordSet!DeptNo + "' And Dept.Branch = '" + gBranch + "' ")
                    ComboDataSelect CmbGrade, FindValue("Select  isnull(Name,'') From Grade Where Grade.Code = '" + mRecordSet!Gradeno + "' And Grade.Branch = '" + gBranch + "' ")
                    
                    'ComboDataSelect CmbNationality, IIf(IsNull(mRecordset!Nationality) = True, "", mRecordset!Nationality)
                    'ComboDataSelect CmbPrevNationality, IIf(IsNull(mRecordset!PrevNationality) = True, "", mRecordset!PrevNationality)
                    
                    Dim n As Integer
                    Dim Rs As New ADODB.Recordset
                    Rs.Open "Select * From Documents Where Branch = '" + gBranch + "' And EMpid = '" + mRecordSet!ID + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                    GridDocument.Rows = 2
                    If Rs.EOF <> True Then
                        n = 1
                        Do While Rs.EOF <> True
                            GridDocument.TextMatrix(n, 1) = Rs!DocNo
                            GridDocument.TextMatrix(n, 2) = Rs!Issuedate
                            GridDocument.TextMatrix(n, 3) = Rs!ExpDate
                            GridDocument.TextMatrix(n, 4) = Rs!DocType
                            n = n + 1
                            GridDocument.Rows = GridDocument.Rows + 1
                            Rs.MoveNext
                        Loop
                    End If
                    Rs.Close
                    
                    Dim rsAddon As New ADODB.Recordset
                    With rsAddon
                        .Open "select * from Addon@E where Branch='" + gBranch + "' And Code = '" + mRecordSet!ID + "' ", Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
                        If .EOF = False Then
                            Dim i As Integer
                            For i = Grid.FixedRows To Grid.Rows - 1
                                Grid.TextMatrix(i, 3) = .Fields(Grid.TextMatrix(i, 1))
                            Next
                        End If
                        .Close
                    End With
                    
                    
                    GridDocument.Rows = GridDocument.Rows - 1
                   ' If GridDocument.Rows = 2 And GridDocument.TextMatrix(1, 1) = "" Then GridDocument.Rows = 2
                    
                    Rs.Open "Select * From Experience Where Branch = '" + gBranch + "' And EMpid = '" + mRecordSet!ID + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                    GridExp.Rows = 2
                    If Rs.EOF <> True Then
                        n = 1
                        Do While Rs.EOF <> True
                            GridExp.TextMatrix(n, 1) = Rs!CompanyName
                            GridExp.TextMatrix(n, 2) = Rs!Designation
                            GridExp.TextMatrix(n, 3) = Rs!FromDate
                            GridExp.TextMatrix(n, 4) = Rs!ToDate
                            GridExp.TextMatrix(n, 5) = Rs!LastSalary
                            GridExp.TextMatrix(n, 6) = Rs!ContactPerson
                            GridExp.TextMatrix(n, 7) = Rs!ReasonforLeave
                            GridExp.TextMatrix(n, 8) = Rs!Country
                            GridExp.TextMatrix(n, 9) = Rs!City
                            n = n + 1
                            GridExp.Rows = GridExp.Rows + 1
                            Rs.MoveNext
                        Loop
                    End If
                    Rs.Close
                    GridExp.Rows = GridExp.Rows - 1
                    Rs.Open "Select * From Qualification Where Branch = '" + gBranch + "' And EMpid = '" + mRecordSet!ID + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                    GridQualification.Rows = 2
                    If Rs.EOF <> True Then
                        n = 1
                        Do While Rs.EOF <> True
                            GridQualification.TextMatrix(n, 1) = Rs!Degree
                            GridQualification.TextMatrix(n, 2) = Rs!University
                            GridQualification.TextMatrix(n, 3) = Rs!PassedDate
                            GridQualification.TextMatrix(n, 4) = Rs!Grade
                            GridQualification.TextMatrix(n, 5) = Rs!Country
                            GridQualification.TextMatrix(n, 6) = Rs!State
                            n = n + 1
                            GridQualification.Rows = GridQualification.Rows + 1
                            Rs.MoveNext
                        Loop
                    End If
                    Rs.Close
                    GridQualification.Rows = GridQualification.Rows - 1
                    GridFamily.Rows = 2
                    Rs.Open "Select * From EmpFamily Where Branch = '" + gBranch + "' And EmpCode = '" + mRecordSet!ID + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                    If Rs.EOF <> True Then
                        n = 1
                        Do While Rs.EOF <> True
                            GridFamily.TextMatrix(n, 1) = Rs!Relation
                            GridFamily.TextMatrix(n, 2) = Rs!FlyMemName
                            GridFamily.TextMatrix(n, 3) = Rs!FlyMemOcup
                            GridFamily.TextMatrix(n, 4) = Rs!FlyMemDOB
                            GridFamily.TextMatrix(n, 5) = Rs!FlyMemEmpAdd
                            n = n + 1
                            GridFamily.Rows = GridFamily.Rows + 1
                            Rs.MoveNext
                        Loop
                    End If
                    Rs.Close
            End If
            mRecordSet.Close
        End If
    End With
    Unload FrmFindEmp
    CmdChange.Enabled = True
    Screen.MousePointer = savedpointer
End Sub

Private Sub CmdGen_Click()
    If PicPersonal.Visible = True Then
        PicPersonal.Visible = False
        CmdGen.BackColor = vbWhite
    Else
        PicPersonal.Visible = True
        PicBasic.Visible = False
        CmdGen.BackColor = &HFFFFC0
        CmdBasic.BackColor = vbWhite
        CmdQualification.BackColor = vbWhite
        CmdDeduction.BackColor = vbWhite
        PicQualification.Visible = False
        PicDed.Visible = False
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
    txtQPassDate.Value = GridQualification.TextMatrix(mRow, 3)
    txtQGrade.Text = GridQualification.TextMatrix(mRow, 4)
    CmbQCity.Text = GridQualification.TextMatrix(mRow, 5)
    CmbQCountry.Text = GridQualification.TextMatrix(mRow, 6)
End Sub

Private Sub CmdQInsert_Click()
    If GridQualification.Rows = 1 Then GridQualification.Rows = 2
    If GridQualification.Rows >= 2 And GridQualification.TextMatrix(1, 1) <> "" Then GridQualification.Rows = GridQualification.Rows + 1
    Dim i As Integer
    i = GridQualification.Rows
    GridQualification.Cols = 7
    
    GridQualification.TextMatrix(i - 1, 1) = txtQDegree.Text
    GridQualification.TextMatrix(i - 1, 2) = txtQUniversity.Text
    GridQualification.TextMatrix(i - 1, 3) = txtQPassDate.Value
    GridQualification.TextMatrix(i - 1, 4) = txtQGrade.Text
    GridQualification.TextMatrix(i - 1, 5) = CmbQCity.Text
    GridQualification.TextMatrix(i - 1, 6) = CmbQCountry.Text
    
    txtQDegree.Text = ""
    txtQUniversity.Text = ""
    'txtQPassDate.Text = ""
    txtQGrade.Text = ""
    ComboDataSelect CmbQCity, ""
    ComboDataSelect CmbQCountry, ""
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

Private Sub CmdQRemove1CmdQRemove_Click()

End Sub

Private Sub CmdQualification_Click()
    If PicQualification.Visible = True Then
        PicQualification.Visible = False
        PicDed.Visible = False
        CmdQualification.BackColor = vbWhite
    Else
        PicQualification.Visible = True
        CmdQualification.BackColor = &HFFFFC0
        PicBasic.Visible = False
        'PicFamily.Visible = False
        CmdGen.BackColor = vbWhite
        CmdBasic.BackColor = vbWhite
        'CmdFamily.BackColor = &H00FFFFFF&
        PicPersonal.Visible = False
        PicDed.Visible = False
        CmdDeduction.BackColor = vbWhite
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
         TxtPassportIssueDt.Text = Format(DtPassportissue.Value, "DD/MM/yyyy")
     DtPassportissue.Visible = False
End Sub

Private Sub DtPermitExp_DateClick(ByVal DateClicked As Date)
     txtPermitExpdt.Text = Format(DtPermitExp.Value, "DD/MM/yyyy")
     DtPermitExp.Visible = False
End Sub

Private Sub DtPermitIssue_DateClick(ByVal DateClicked As Date)
     txtPermitIssueDt.Text = Format(DtPermitIssue.Value, "DD/MM/yyyy")
     DtPermitIssue.Visible = False
End Sub

Private Sub DtVisaExp_DateClick(ByVal DateClicked As Date)
     txtVisaExpDt.Text = Format(DtVisaExp.Value, "DD/MM/yyyy")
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
    txtnDistrict.Text = txtDistrict.Text
    txtNPin.Text = txtLPin.Text
    cmbncity.Text = cmbLcity.Text
    CmbNState.Text = CmbLState.Text
    CmbnCountry.Text = cmbLCountry.Text
End Sub

Private Sub cmdSave_Click()
    Dim rsData As New ADODB.Recordset, mEmpId As String
    
    
    If CheckValidations() = False Then Exit Sub
    
    If CmbDepartment.Text = "" Then
        MsgBox "Department not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbPost.Text = "" Then
        MsgBox "Post not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbCategory.Text = "" Then
        MsgBox "Employee Category not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbPostJoin.Text = "" Then
        MsgBox "post join not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbGrade.Text = "" Then
        MsgBox "Grade not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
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
    
    'If UCase(lblMode.Caption) = "EDIT MODE" Then
    If OptReqNo.Value = True Then
    ElseIf OptReqYes.Value = True Then
        Dim mTotalemp As Double, mReqEmp As Double
        mTotalemp = Val(FindValue("Select isnull(count(*),0) From Employee Inner join Shift on Employee.Shift = Shift.code Inner Join Addon@E On Addon@E.Code=Employee.empid Inner Join Dept on Dept.Code = Employee.Deptno Inner Join Post on Post.Code = Employee.PostNo Where F007 = '" + Grid.TextMatrix(6, 3) + "' And Dept.Name ='" + CmbDepartment.Text + "' and F002 ='" + Grid.TextMatrix(1, 3) + "' and F003 ='" + Grid.TextMatrix(2, 3) + "'  and F004 ='" + Grid.TextMatrix(3, 3) + "' And Shift.name ='" + CmbShift.Text + "' and Post.Name ='" + CmbPost.Text + "' and Employee.Status ='W'"))
        mReqEmp = Val(FindValue("Select isnull(sum(isnull(noofworkers,0)),0) From Crewsize Where PLant = '" + Grid.TextMatrix(6, 3) + "' And Department ='" + CmbDepartment.Text + "' and Division ='" + Grid.TextMatrix(1, 3) + "' and DyDivision ='" + Grid.TextMatrix(2, 3) + "'  and Section ='" + Grid.TextMatrix(3, 3) + "' And Shift ='" + CmbShift.Text + "' And Post = '" + CmbPost.Text + "'"))
           If (mTotalemp + 1) > Val(mReqEmp) Then
                  MsgBox "Pending requirement not found ,Can't Save ", vbOKOnly + vbInformation
                  Exit Sub
            End If
    End If
    If UCase(LblMode.Caption) = "ADD MODE" Then
        mEmpId = FindValue("Select Isnull(Max(Empid),0) From Employee")
            If mEmpId = "" Then mEmpId = "100001"
            If (Val(mEmpId) + 1) > 99999 And (Val(mEmpId) + 1) < 1000000 Then mEmpId = Trim(Str(Val(mEmpId) + 1))
            If (Val(mEmpId) + 1) > 9999 And (Val(mEmpId) + 1) < 100000 Then mEmpId = "1" + Trim(Str(Val(mEmpId) + 1))
            If (Val(mEmpId) + 1) > 999 And (Val(mEmpId) + 1) < 10000 Then mEmpId = "10" + Trim(Str(Val(mEmpId) + 1))
            If (Val(mEmpId) + 1) > 99 And (Val(mEmpId) + 1) < 1000 Then mEmpId = "100" + Trim(Str(Val(mEmpId) + 1))
            If (Val(mEmpId) + 1) > 9 And (Val(mEmpId) + 1) < 100 Then mEmpId = "1000" + Trim(Str(Val(mEmpId) + 1))
            If (Val(mEmpId) + 1) < 10 Then mEmpId = "00000" + Trim(Str(Val(mEmpId) + 1))
    Else
        mEmpId = LblEmpid.Caption
    End If
    
    Xmain.gsDbDbf.BeginTrans
    
        If UCase(LblMode.Caption) <> "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Delete From Employee Where Branch = '" + gBranch + "'  And Empid = '" + mEmpId + "'"
        End If
        OpenRsAdd rsData, "Employee"
        With rsData
            .AddNew
            NullValueCheck rsData
            !Empid = mEmpId
            !Name = txtFName.Text
            !DeptNo = FindValue("Select Code From Dept Where Branch ='" + gBranch + "' And Name ='" + CmbDepartment.Text + "'")
            !PostNoJoin = FindValue("Select Code From Post Where Branch ='" + gBranch + "' And Name = '" + CmbPostJoin.Text + "'")
            !Postno = FindValue("Select Code From Post Where Branch ='" + gBranch + "' And Name = '" + CmbPost.Text + "'")
            !Gradeno = FindValue("Select Code From Grade where Branch ='" + gBranch + "' And Name ='" + CmbGrade.Text + "'")
            !cateno = FindValue("Select CAteno From EmpCategory Where Branch ='" + gBranch + "' And Category ='" + CmbDepartment.Text + "'")
            If txtJoinDate.Text = "" Then txtJoinDate.Text = "01/01/1900"
                !DOJ = Format(txtJoinDate.Text, "DD-mmm-yyyy")
            If txtBirthdate.Text = "" Then
                txtBirthdate.Text = "01/01/1900"
            End If
            !DOB = Format(Replace(txtBirthdate.Text, "`", ""), "dd-mmm-yyyy")
            !DOI = Format(txtIncDate.Text, "DD-MMM-YYYY")
            !DOL = Format(txtLeaveDate.Text, "DD-MMM-YYYY")
            !DOR = Format(txtRetireDate.Text, "DD-MMM-YYYY")
            !DOc = Format(txtConfDate.Text, "DD-MMM-YYYY")
            
            !Daysperperiod = Val(txtDays.Text)
            !HrsPerDay = Val(txtHrs.Text)
            !Ratehour = Val(txtRate.Text)
            
            !Emptype = IIf(CmbSalType.ListIndex = -1, 0, CmbSalType.ListIndex)
            !EmpCompid = txtCompId.Text
            !Accno = txtAccNo.Text
            !Bank = IIf(TxtBankName.Text = "", " ", TxtBankName.Text)
            If TxtBankName.Text <> "" Then !BKCode = FindValue("Select isnull(Code,'') from Master Where Branch = '" + gBranch + "' And Name = '" + TxtBankName.Text + "'")
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            !UptoDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = FrmPassWord.gUser
            !EnteredBy = FrmPassWord.gUser
            !Status = IIf(OptWorking.Value = True, "W", "L")
            !WKDays = 6
            !PayMode = IIf(CmbPaymentmode.ListIndex = -1, 0, CmbPaymentmode.ListIndex)
            !Basic = Val(txtBasic.Text)
            !Prefix = CmbPrefix.ListIndex
            !pfappl = IIf(ChkPf.Value = 1, 1, 0)
            !pf = IIf(ChkPf.Value = 1, 1, 0)
            !tdsappl = IIf(ChkTDS.Value = 1, 1, 0)
            !ESICappl = IIf(ChkESIC.Value = 1, 1, 0)
            !LWFappl = IIf(ChkLWF.Value = 1, 1, 0)
            !fpfappl = IIf(ChkFPF.Value = 1, 1, 0)
            !fpfno = txtFPFno.Text
            !ProfAppl = IIf(ChkProf.Value = 1, 1, 0)
            !Ptno = txtPtno.Text
            !PFNO = txtPFNO.Text
            !EsicNo = TxtESICNO.Text
            !LWFNo = txtLWFNO.Text
            !Pan = Txttdsno.Text
            !WKholi1 = CmbWH1.Text
            Dim mShift As String
            mShift = FindValue("Select Code From Shift Where Branch  ='" + gBranch + "' And Name = '" + CmbShift.Text + "'")
            !Shift = mShift
            !cateno = FindValue("Select Cateno From EmpCategory Where Branch ='" + gBranch + "' And category ='" + CmbCategory.Text + "'")
            '!Ratehour = 12
            '!DOc = !DOJ
            !EnteredBy = "EXTERNAL"
            .Update
            .Close
        End With
        
        
        
      Dim mContractor As String
       mContractor = ""
        If UCase(LblMode.Caption) <> "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Delete From Addon@E Where Branch = '" + gBranch + "'  And Code = '" + mEmpId + "'"
        End If
         Dim rsAddon As New ADODB.Recordset
                        With rsAddon
                            OpenRsAdd rsAddon, "Addon@E"
                            .AddNew
                            !Branch = gBranch
                            !Code = mEmpId
                            For i = Grid.FixedRows To Grid.Rows - 1
                                Dim mf As String
                                mf = Grid.TextMatrix(i, 1)
                                If UCase(mf) = "F005" Then
                                    mContractor = Grid.TextMatrix(i, 3)
                                Else
                                   
                                End If
                                rsAddon.Fields("" + mf + "") = Grid.TextMatrix(i, 3)
                             !F008 = txtCompId.Text
                            Next
                            .Update
                            .Close
                        End With
                        'Next
        
        
        
        
        If UCase(LblMode.Caption) = "ADD MODE" Then
            Dim mConn1 As New ADODB.Connection
            mConn1.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
'            Dim rsmain As New ADODB.Recordset
'            rsmain.CursorLocation = adUseClient
'            rsmain.Open "Select * from Master Where 1=2", mConn, adOpenKeyset, adLockPessimistic
'            rsmain.AddNew
'            rsmain!ID = mEmpId
'            rsmain!Name = txtFName.Text + "NEw"
'            rsmain!Flag = "L"
'            rsmain!BaseGr = "E"
'            rsmain!Contractor = mContractor
'            rsmain!Opening = "0"
'            rsmain.Save App.Path + "\GeneralData.mdb", adPersistADTG
            
            mConn1.Execute "Insert into Master (ID,Name,Flag,BaseGr,Contractor,Opening)  Values ('" + mEmpId + "','" + txtFName.Text + "' ,'L','E','" + mContractor + "',0) "
            
            mConn1.Close
        End If
        
        
        'Dim i As Integer
        If UCase(LblMode.Caption) <> "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Delete From EmpFamily Where Branch = '" + gBranch + "'  And EmpCode = '" + mEmpId + "'"
        End If
        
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
                    !HWSerial = gHWSERial
                    !HWSerial2 = gHWSERial
                    !TouchValue = Format(Now, "yyyymmddhhmmss")
                    !Authorise = "A00"
                    !AuthIds = FrmPassWord.gUser
                    !EnteredBy = FrmPassWord.gUser
                    .Update
                    .Close
                End With
            End If
        Next
        
        Dim mCate As String
        mCate = FindValue("Select Cateno From EmpCategory Where Branch ='" + gBranch + "' And category ='" + CmbCategory.Text + "'")
        If UCase(LblMode.Caption) <> "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Delete From EmpAllowDeduct Where Branch = '" + gBranch + "'  And Empid = '" + mEmpId + "'"
        End If
                
        Dim mrs As New ADODB.Recordset
        mrs.Open "Select * From AllowMaster Where Branch = '" + gBranch + "' and CateNo = '" + mCate + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
        If mrs.EOF <> True Then
          Do While mrs.EOF <> True
                OpenRsAdd rsData, "EmpAllowDeduct"
                With rsData
                    .AddNew
                    NullValueCheck rsData
                    !Empid = mEmpId
                    !Branch = gBranch
                    !AppESIC = mrs!AppESIC
                    !AppESICfix = mrs!AppESICfix
                    !AppFPF = mrs!AppFPF
                    !AppFPFfix = mrs!AppFPFfix
                    !AppLWF = mrs!AppLWF
                    !AppLWFFIX = mrs!AppLWFFIX
                    !AppMisc = mrs!AppMisc
                    !AppMiscFix = mrs!AppMiscFix
                    !AppPF = mrs!AppPF
                    !AppPFfix = mrs!AppPFfix
                    !AppPT = mrs!AppPT
                    !AppPTfix = mrs!AppPTfix
                    !AppTDS = mrs!AppTDS
                    !AppTDSfix = mrs!AppTDSfix
                    !Category = mrs!cateno
                    !Code = mrs!Code
                    !CurrVal = mrs!CurrVal
                    !EqAmt = mrs!EqAmt
                    !Equation = mrs!Equation
                    !Fld = mrs!Fld
                    !Head = mrs!Head
                    !PostCode = mrs!PostCode
                    !PostDCode = mrs!PostDCode
                    !ToConsider = mrs!ToConsider
                    !ToPrint = mrs!ToPrint
                    !Type = mrs!Type
                    !HWSerial = gHWSERial
                    !HWSerial2 = gHWSERial
                    !TouchValue = Format(Now, "yyyymmddhhmmss")
                    !Authorise = "A00"
                    !AuthIds = FrmPassWord.gUser
                    !EnteredBy = FrmPassWord.gUser
                    .Update
                    .Close
                End With
            mrs.MoveNext
            Loop
       End If
       mrs.Close
        
'        If UCase(lblMode.Caption) <> "ADD MODE" Then
'            Xmain.gsDbDbf.Execute "Delete From EmpBasicSlab Where Branch = '" + gBranch + "'  And empid = '" + mEmpid + "'"
'        End If
'
'        For i = 1 To GridBasic.Rows - 1
'            If GridBasic.TextMatrix(i, 1) <> "" Then
'                OpenRsAdd rsData, "EmpBasicSlab"
'                With rsData
'                    .AddNew
'                    NullValueCheck rsData
'                    !Empid = mEmpid
'                    !Branch = gBranch
'                    !Basic = Val(GridBasic.TextMatrix(i, 1))
'                    !FromDate = Format(GridBasic.TextMatrix(i, 2), "DD-MMM-YYYY")
'                    !ToDate = Format(GridBasic.TextMatrix(i, 3), "DD-MMM-YYYY")
'                    .Update
'                    .Close
'                End With
'            End If
'        Next
        
        
        If txtReq.Text <> "" Then
            If UCase(LblMode.Caption) <> "ADD MODE" Then
                Xmain.gsDbDbf.Execute "Delete From EmpReq Where Branch = '" + gBranch + "'  And empid = '" + mEmpId + "'"
            End If
                OpenRsAdd rsData, "EmpReq"
                With rsData
                    .AddNew
                    NullValueCheck rsData
                    !Empid = mEmpId
                    !Branch = gBranch
                    !ReqNo = txtReq.Text
                    .Update
                    .Close
                End With
        End If
        
        If UCase(LblMode.Caption) <> "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Delete From Qualification Where Branch = '" + gBranch + "'  And Empid = '" + mEmpId + "'"
        End If
         For i = 1 To GridQualification.Rows - 1
            If GridQualification.TextMatrix(i, 1) <> "" Then
                OpenRsAdd rsData, "Qualification"
                With rsData
                    .AddNew
                    NullValueCheck rsData
                    !Empid = mEmpId
                    !Branch = gBranch
                    !Degree = GridQualification.TextMatrix(i, 1)
                    !University = GridQualification.TextMatrix(i, 2)
                    !PassedDate = GridQualification.TextMatrix(i, 3)
                    !Grade = GridQualification.TextMatrix(i, 4)
                    !Country = GridQualification.TextMatrix(i, 5)
                    !State = GridQualification.TextMatrix(i, 6)
                    .Update
                    .Close
                End With
            End If
        Next
        
        If UCase(LblMode.Caption) <> "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Delete From Experience Where Branch = '" + gBranch + "'  And Empid = '" + mEmpId + "'"
        End If
         For i = 1 To GridExp.Rows - 1
            If GridExp.TextMatrix(i, 1) <> "" Then
                OpenRsAdd rsData, "Experience"
                With rsData
                    .AddNew
                    NullValueCheck rsData
                    !Empid = mEmpId
                    !Branch = gBranch
                    !CompanyName = GridExp.TextMatrix(i, 1)
                    !Designation = GridExp.TextMatrix(i, 2)
                    !FromDate = GridExp.TextMatrix(i, 3)
                    !ToDate = GridExp.TextMatrix(i, 4)
                    !LastSalary = GridExp.TextMatrix(i, 5)
                    !ContactPerson = GridExp.TextMatrix(i, 6)
                    !ReasonforLeave = GridExp.TextMatrix(i, 7)
                    !Country = GridExp.TextMatrix(i, 8)
                    !City = GridExp.TextMatrix(i, 9)
                    .Update
                    .Close
                End With
            End If
        Next
        If UCase(LblMode.Caption) <> "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Delete From Documents Where Branch = '" + gBranch + "'  And Empid = '" + mEmpId + "'"
        End If
         For i = 1 To GridDocument.Rows - 1
            If GridDocument.TextMatrix(i, 1) <> "" Then
                OpenRsAdd rsData, "Documents"
                With rsData
                    .AddNew
                    NullValueCheck rsData
                    !Empid = mEmpId
                    !Branch = gBranch
                    !DocNo = GridDocument.TextMatrix(i, 1)
                    !DocType = GridDocument.TextMatrix(i, 4)
                    !Issuedate = GridDocument.TextMatrix(i, 2)
                    !ExpDate = GridDocument.TextMatrix(i, 3)
                    .Update
                    .Close
                End With
            End If
        Next
        If UCase(LblMode.Caption) <> "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Delete From EmpAddress Where Branch = '" + gBranch + "'  And Empid = '" + mEmpId + "'"
        End If
        OpenRsAdd rsData, "EmpAddress"
        With rsData
            .AddNew
            NullValueCheck rsData
            !Empid = mEmpId
            !EduQuali = TxtEduQualification.Text
            !Sex = IIf(OptMale.Value = True, "M", "F")
            !Married = IIf(OptMarriedYes.Value = True, 1, 0)
            !SeniorCitizen = IIf(OptSeniorYes.Value = True, 1, 0)
            !Type = CmbSalType.ListIndex
            !add1 = Trim(TxtLAdrl1.Text)
            !add2 = Trim(TxtLAdrl2.Text)
            !add3 = Trim(TxtLAdrl3.Text)
            !City = cmbLcity.Text
            !District = txtDistrict.Text
            !pin = txtLPin.Text
            !District = txtDistrict.Text
            !State = CmbLState.Text
            
            !Visano = txtVisa.Text
            Dim mRecordSet As New ADODB.Recordset
            
            mRecordSet.Open "Select * From Tfatcountry Where Name = '" + cmbLCountry.Text + "'", Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
            If mRecordSet.EOF <> True Then
                 !CountryNo = mRecordSet!Code
            End If
            mRecordSet.Close
            
            !SeniorCitizen = mSenior
            !nadd1 = Trim(TxtNAdrl1.Text)
            !nadd2 = Trim(TxtNAdrl2.Text)
            !nadd3 = Trim(TxtNAdrl3.Text)
            !nCity = Trim(cmbncity.Text)
            !npin = txtNPin.Text
            !nDistrict = txtnDistrict.Text
            !nState = CmbNState.Text
            
            mRecordSet.Open "Select * From Tfatcountry Where Name = '" + CmbnCountry.Text + "'", Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
            If mRecordSet.EOF <> True Then
                 !nCountryNo = mRecordSet!Code
            End If
            mRecordSet.Close
            
            !Email = txtEmail.Text
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = FrmPassWord.gUser
            !EnteredBy = FrmPassWord.gUser
            !tel1 = txtLocalTelNo.Text
            !ntel1 = TxtNTelNo.Text
            !Fax1 = TxtLFaxNO.Text
            !nFax1 = txtNFaxNo.Text
            If CmbReligion.Text <> "" Then
            !ReligionNo = FindValue("Select isnull(Code,'') From Religion Where Branch = '" + gBranch + "' And Name = '" + CmbReligion.Text + "'")
            End If
            '!Nationality = CmbNationality.Text
            '!PrevNationality = CmbPrevNationality.Text
            !Mobileno = TxtMobile.Text
            !BirthPlace = TxtPBirth.Text
            !BirthCountry = CmbCBirth.Text
            .Update
            .Close
        End With
          
        If UCase(LblMode.Caption) = "ADD MODE" Then
            Xmain.gsDbDbf.Execute "Update Requisation Set Pending = Pending -1 Where Replace(convert(varchar(11),docdate,106),' ','-') + Srl ='" + txtReq.Text + "'"
        End If
        
    Xmain.gsDbDbf.CommitTrans
    CmdChange.Enabled = True
    cmdDelete.Enabled = True
    cmdFind.Enabled = True
    cmdAdd.Enabled = True
    MsgBox "Saved Succesfully ", vbOKOnly + vbInformation
    LblMode.Caption = "View Mode"
    PicBasic.Enabled = False
    PicDed.Enabled = False
    PicPersonal.Enabled = False
    PicQualification.Enabled = False
    txtFName.Enabled = False
    txtCompId.Enabled = False
    CmbPrefix.Enabled = False
    
End Sub

Private Sub DtExp_DateClick(ByVal DateClicked As Date)
        'txtDocExpDt.Text = Format(DtExp.Value, "DD/MM/yyyy")
        'DtExp.Visible = False
End Sub

Private Sub DtIssue_DateClick(ByVal DateClicked As Date)
        'txtDocIssueDt.Text = Format(DtIssue.Value, "DD/MM/yyyy")
        'DtIssue.Visible = False
End Sub



 
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
 '   MsgBox KeyCode
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
   ' If KeyAscii = vbKeyEscape Then
   '     cmbAddon.Visible = False
   ' End If
End Sub

Private Sub Form_Load()
    Me.Height = 9660
    Me.Width = 15210
    Me.Top = 100
    Me.Left = 100
    'FrmMain.Toolbar1.Visible = False
    cmdSave.Enabled = False
    gBranch = "HO0000"
    CmbPrefix.Text = "Mr."
    XButton1.Enabled = False
    'DtDrLicExp.Value = Format(Now, "DD/MM/YYYY")
    'DtDrLicIssue.Value = Format(Now, "DD/MM/YYYY")
    txtBirthdate.Text = Format(Now, "DD/MM/YYYY")
    txtDocExpDt.Value = Format(Now, "DD/MM/YYYY")
    txtDocIssueDt.Value = Format(Now, "DD/MM/YYYY")
    txtExpFromDt.Value = Format(Now, "DD/MM/YYYY")
    txtExpTodt.Value = Format(Now, "DD/MM/YYYY")
    txtQPassDate.Value = Format(Now, "DD/MM/YYYY")
    txtIncDate.Text = Format(Now, "DD/MM/YYYY")
    txtRetireDate.Text = Format(Now, "DD/MM/YYYY")
    txtLeaveDate.Text = Format(Now, "DD/MM/YYYY")
    txtJoinDate.Text = Format(Now, "DD/MM/YYYY")
    CmdGen_Click
    'FromDate.Value = Format(Now, "DD/MM/YYYY")
    'ToDate.Value = Format(Now, "DD/MM/YYYY")
    Set Cnndatabase = Nothing
    
    Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    
    Dim rsFind As New ADODB.Recordset
        If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' ") = "" Then
              Xmain.gsDbDbf.Execute "Create Table Addon@E (F001 varchar(100),Branch varchar(10),Code varchar(100))"
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='F002'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add F002 varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set F002 = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='F003'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add F003 varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set F003 = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='F004'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add F004 varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set F004 = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='F005'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add F005 varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set F005 = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='F006'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add F006 varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set F006 = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='F007'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add F007 varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set F007 = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='F008'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add F008 varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set F008 = '' "
        End If
         If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='F009'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add F009 varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set F009 = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='F010'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add F010 varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set F010 = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='F001'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add F001 varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set F001 = '' "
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
    
    'cmbLcity.Clear
    'cmbncity.Clear
    CmbQCity.Clear
    CmbExpCity.Clear
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Code,City From (Select '' as Code ,'' as City Union All Select Distinct '',City From " + Xmain.gsDataDbf + ".dbo.EmpAddress where city<>'' Union All Select Distinct '',nCity From " + Xmain.gsDataDbf + ".dbo.EmpAddress where nCity<>'' Union All Select Code,Name from Tfatcity)  as a Order By 2", Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbQCity.AddItem .Fields(1)
                CmbExpCity.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Code,STATE From (Select '' as Code ,'' as State Union All Select Distinct '',State From " + Xmain.gsDataDbf + ".dbo.EmpAddress where State<>'' Union All Select Distinct '',nState From " + Xmain.gsDataDbf + ".dbo.EmpAddress where nState<>'' Union All Select Code,Name from TfatState Where Country='1')  as a Order By 2", Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbLState.AddItem .Fields(1)
                CmbNState.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
'    With rsFind
'        .CursorLocation = adUseClient
'        .Open "Select Distinct City From EmpAddress Order by 1", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
'        If .EOF = False Then
'            .MoveFirst
'            Do While .EOF = False
'                CmbLCity.AddItem .Fields(0)
'                CmbNCity.AddItem .Fields(0)
'                CmbQCity.AddItem .Fields(0)
'                CmbExpCity.AddItem .Fields(0)
'                .MoveNext
'            Loop
'        End If
'        .Close
'    End With

    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '',''  Union All Select Code,Name from TfatCountry Order By 2", Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                'cmbLCountry.AddItem .Fields(1)
                'CmbnCountry.AddItem .Fields(1)
                CmbQCountry.AddItem .Fields(1)
                CmbFBirthCountry.AddItem .Fields(1)
                CmbCBirth.AddItem .Fields(1)
                CmbExpCountry.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All select Code,Name from Shift Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbShift.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All select Code,Name from Dept Where Branch = '" + gBranch + "' Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbDepartment.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
     'CmbNationality
    If FindValue("Select Name From sysobjects where Name = 'Nationality'") <> "" Then
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All select NationalityCode,NationalityName from Nationality Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbNationality.AddItem .Fields(1)
                CmbPrevNationality.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
    End If
     With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All Select Code,Name from Post Where Branch ='" + gBranch + "' Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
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
        .Open "Select '','' Union All select Cateno,Category from EmpCategory Where Branch ='" + gBranch + "' Order By 1", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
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
        .Open "Select Code,Name from grade Where Branch ='" + gBranch + "' Order By 1", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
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
        .Open "Select '','' Union All select Code,Name from Religion Where Branch ='" + gBranch + "' Order By 1", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbReligion.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
     With rsFind
        .CursorLocation = adUseClient
        .Open "Select '','' Union All Select Code,Name from Master Where Branch ='" + gBranch + "' And BaseGr='B' Order By 2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        TxtBankName.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                TxtBankName.AddItem .Fields(1)
                .MoveNext
            Loop
        End If
        .Close
    End With
        
        
        If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpBasicSlab'") = "" Then
               Xmain.gsDbDbf.Execute "Create Table EmpBasicSlab (Empid Varchar(11),Branch Varchar(6), Basic MOney,FromDate datetime, ToDate Datetime) "
        End If
        
        If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Qualification'") = "" Then
               Xmain.gsDbDbf.Execute "Create Table Qualification (Empid Varchar(11),Branch Varchar(6), Degree Varchar(100), University Varchar(254), PassedDate DateTime, Grade Varchar(100), Country Varchar(100), State Varchar(100)) "
        End If
        If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Experience'") = "" Then
               Xmain.gsDbDbf.Execute "Create Table Experience  (Empid Varchar(11),Branch Varchar(6),CompanyName Varchar(254), Designation Varchar(100), FromDate DateTime , ToDate DateTime , LastSalary Money, ContactPerson Varchar(100), ReasonforLeave Varchar(254), Country Varchar(100), City Varchar(100))"
        End If
        If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Documents'") = "" Then
               Xmain.gsDbDbf.Execute "Create Table Documents  (Empid Varchar(11),Branch Varchar(6),DocNo Varchar(100), DocType Varchar(254), IssueDate DateTime, ExpDate DateTime,Remarks Text)"
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='Nationality'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add Nationality varchar(100)"
              Xmain.gsDbDbf.Execute "Update EmpAddress Set Nationality = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='PrevNationality'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add PrevNationality varchar(100)"
              Xmain.gsDbDbf.Execute "Update EmpAddress Set PrevNationality = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='MobileNo'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add MobileNo varchar(100)"
              Xmain.gsDbDbf.Execute "Update EmpAddress Set MobileNo = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Employee' And Column_Name='Bank'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Employee Add Bank varchar(100)"
              'Xmain.gsDbDbf.Execute "Update Employee Set Bank = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Addon@E' And Column_Name='Branch'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Addon@E Add Branch varchar(100)"
              Xmain.gsDbDbf.Execute "Update Addon@E Set Branch = '' "
        End If
        
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='Branch'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add Branch varchar(100)"
              Xmain.gsDbDbf.Execute "Update EmpAddress Set Branch = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='BirthPlace'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add BirthPlace varchar(100)"
              Xmain.gsDbDbf.Execute "Update EmpAddress Set BirthPlace = '' "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpAddress' And Column_Name='BirthCountry'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table EmpAddress Add BirthCountry varchar(100)"
              Xmain.gsDbDbf.Execute "Update EmpAddress Set BirthCountry = '' "
        End If
             
        If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpReq'") = "" Then
               Xmain.gsDbDbf.Execute "Create Table EmpReq (Empid Varchar(11),Branch Varchar(6), ReqNo varchar(100)) "
        End If
             
   
    ComboDataSelect CmbPaymentmode, "Cash"
    
    PicBasic.Enabled = False
    PicDed.Enabled = False
    PicPersonal.Enabled = False
    PicQualification.Enabled = False
    txtFName.Enabled = False
    txtCompId.Enabled = False
    CmbPrefix.Enabled = False
    
    
'    Addon1.Caption = FindValue("select ISNULL(Head,'') from Addons where subtype = '@e'  and fld ='F001' ")
'    Addon2.Caption = FindValue("select ISNULL(Head,'') from Addons where subtype = '@e' and fld ='F002' ")
'    Addon3.Caption = FindValue("select ISNULL(Head,'') from Addons where subtype = '@e'  and fld ='F003' ")
'    Addon4.Caption = FindValue("select ISNULL(Head,'') from Addons where subtype = '@e'  and fld ='F004' ")
'    Addon5.Caption = FindValue("select ISNULL(Head,'') from Addons where subtype = '@e'  and fld ='F005' ")
'    Addon6.Caption = FindValue("select ISNULL(Head,'') from Addons where subtype = '@e'  and fld ='F006' ")
'    Addon7.Caption = FindValue("select ISNULL(Head,'') from Addons where subtype = '@e'  and fld ='F007' ")
'    Addon8.Caption = FindValue("select ISNULL(Head,'') from Addons where subtype = '@e' and fld ='F008' ")
'    Addon9.Caption = FindValue("select ISNULL(Head,'') from Addons where subtype = '@e' and fld ='F009' ")
'    Addon10.Caption = FindValue("select ISNULL(Head,'') from Addons where subtype = '@e' and fld ='F010' ")
'
'    If Addon6.Caption = "" Then Addon6.Caption = "Addon field6"
'    If Addon7.Caption = "" Then Addon7.Caption = "Addon field7"
'    If Addon8.Caption = "" Then Addon8.Caption = "Addon field8"
'    If Addon9.Caption = "" Then Addon9.Caption = "Addon field9"
'    If Addon10.Caption = "" Then Addon10.Caption = "Addon field10"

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


Private Sub sdsdsd_Click()

End Sub

Private Sub MonthView2_DateClick(ByVal DateClicked As Date)
        txtTodtExp.Text = Format(CalTodateExp.Value, "DD/MM/yyyy")
        CalFromDateExp.Visible = False
End Sub

Private Sub jcbutton1_Click()
    
End Sub

Private Sub Frm_Click()

End Sub

Private Sub TxtAddon6_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = 115 Then
'        With FrmMaster
'            .Show vbModal
'            If .Tag <> "" Then
'                TxtAddon6.Text = .Tag
'            End If
'
'        End With
'        Unload FrmMaster
'    End If
End Sub

Private Sub TxtAddon7_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 115 Then
        With FrmFindEmp
            .Label12.Caption = "Executive Selection"
            .Tag = "Salesman"
            .Show vbModal
            If .Tag <> "" Then
                TxtAddon7.Text = .mName + "-" + .mCode
            End If
            
        End With
        Unload FrmFindEmp
    End If
End Sub

Private Sub TxtAddon8_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 115 Then
        With FrmFindEmp
            .Label12.Caption = "TL Selection"
            .Tag = "TL"
            .Show vbModal
            If .Tag <> "" Then
                TxtAddon8.Text = .mName + "-" + .mCode
            End If
            
        End With
        Unload FrmFindEmp
    End If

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
'    If KeyCode = 13 Then
'        If (Grid.Rows - 1) > Grid.RowSel Then
'            Grid.RowSel = Grid.RowSel + 1
'            'Grid.RowSel = mRow
'            Grid.ColSel = 3
'            Grid_Click
'        Else
'            cmbAddon.Visible = False
'            'CmdAccept.SetFocus
'        End If
'    ElseIf KeyCode = 27 Then
'        cmbAddon.Visible = False
'    End If
End Sub

Private Sub OptMale_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub OptMarriedYes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub OptSeniorYes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub OptWorking_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtAccNo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub TxtBankName_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtBasic_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtBirthDate_Click()
'    calBirth.Visible = True
'    CalJoin.Visible = False
'    CalIncriment.Visible = False
'    CalLeave.Visible = False
'    CalIncriment.Visible = False
'    CalRetire.Visible = False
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
'    If IsDate(txtBirthDate.Text) = False And txtBirthDate.Text <> "" Then
'        MsgBox "Not valid date", vbOKOnly + vbInformation
'        txtBirthDate.SetFocus
'        calBirth.Visible = False
'    End If
    txtLeaveDate.Text = DateAdd("yyyy", 58, txtBirthdate.Text)
    txtRetireDate.Text = DateAdd("yyyy", 58, txtBirthdate.Text)
End Sub

Private Sub txtCompId_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtDays_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtDistrict_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtDocExpDt_Click()
'    If DtExp.Visible = True Then
'        DtExp.Visible = False
'    Else
'        DtExp.Visible = True
'    End If
End Sub

Private Sub txtDocExpDt_LostFocus()
'    If IsDate(txtDocExpDt.Text) = False And txtDocExpDt.Text <> "" Then
'        MsgBox "Not valid date", vbOKOnly + vbInformation
'        txtDocExpDt.SetFocus
'    End If
End Sub

Private Sub txtDocIssueDt_Click()
'    If DtIssue.Visible = True Then
'        DtIssue.Visible = False
'    Else
'        DtIssue.Visible = True
'    End If
End Sub

Private Sub txtDocIssueDt_LostFocus()
'    If IsDate(txtDocIssueDt.Text) = False And txtDocIssueDt.Text <> "" Then
'        MsgBox "Not valid date", vbOKOnly + vbInformation
'        txtDocIssueDt.SetFocus
'    End If
End Sub

Private Sub TxtEduQualification_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then CmdBasic_Click
End Sub

Private Sub TxtESICNO_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtExpFromDt_Click()
'    If CalFromDateExp.Visible = True Then
'        CalFromDateExp.Visible = False
'    Else
'        CalFromDateExp.Visible = True
'    End If
End Sub

Private Sub txtExpFromDt_LostFocus()
'    If IsDate(txtExpFromDt.Text) = True And txtExpFromDt.Text <> "" Then
'    Else
'        MsgBox "Not valid date", vbOKOnly + vbInformation
'        txtExpFromDt.SetFocus
'    End If
End Sub

Private Sub txtExpSalary_Change()
    If IsNumeric(txtExpSalary.Text) = False Then
        txtExpSalary.Text = ""
    End If
End Sub

Private Sub txtExpTodt_Click()
'    If CalTodateExp.Visible = True Then
'    Else
'        CalTodateExp.Visible = False
'    End If
End Sub

Private Sub txtExpTodt_LostFocus()
'    If IsDate(txtExpTodt.Text) = False And txtExpTodt.Text <> "" Then
'        MsgBox "Not valid date", vbOKOnly + vbInformation
'        txtExpTodt.SetFocus
'    End If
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

Private Sub txtFName_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtFPFno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtHrs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtIncDate_Click()
'        calBirth.Visible = False
'        CalJoin.Visible = False
'        CalIncriment.Visible = False
'        CalLeave.Visible = False
'        CalIncriment.Visible = False
'        CalRetire.Visible = False
'        CalIncriment.Visible = True
End Sub


Private Sub txtIssueDt_Click()
    DtIssue.Visible = True
End Sub

Private Sub txtIncDate_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtIncDate_LostFocus()
'    If IsDate(txtIncDate.Text) = False And txtIncDate.Text <> "" Then
'        MsgBox "Not valid date", vbOKOnly + vbInformation
'        txtIncDate.SetFocus
'    End If
End Sub

Private Sub txtJoinDate_Click()
'        calBirth.Visible = False
'        CalJoin.Visible = False
'        CalIncriment.Visible = False
'        CalLeave.Visible = False
'        CalIncriment.Visible = False
'        CalRetire.Visible = False
'        CalJoin.Visible = True
End Sub

Private Sub txtJoinDate_LostFocus()
'    If IsDate(txtJoinDate.Text) = False And txtJoinDate.Text <> "" Then
'        MsgBox "Not valid date", vbOKOnly + vbInformation
'        txtJoinDate.SetFocus
'    End If
End Sub

Private Sub TxtLAdrl1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub TxtLAdrl2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub TxtLAdrl3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtLeaveDate_Click()
'        calBirth.Visible = False
'        CalJoin.Visible = False
'        CalIncriment.Visible = False
'        CalLeave.Visible = False
'        CalIncriment.Visible = False
'        CalRetire.Visible = False
'        CalLeave.Visible = True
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
'    If IsDate(txtLeaveDate.Text) = False And txtLeaveDate.Text <> "" Then
'        MsgBox "Not valid date", vbOKOnly + vbInformation
'        txtLeaveDate.SetFocus
'    End If
End Sub

Private Sub TxtLFaxNO_Change()
    If IsNumeric(TxtLFaxNO.Text) = False Then
        TxtLFaxNO.Text = ""
    End If
End Sub

Private Sub TxtLFaxNO_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtLocalTelNo_Change()
    If IsNumeric(txtLocalTelNo.Text) = False Then
        txtLocalTelNo.Text = ""
    End If
End Sub

Private Sub txtLocalTelNo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtLPin_Change()
    If IsNumeric(txtLPin.Text) = False Then
        txtLPin.Text = ""
    End If
End Sub

Private Sub txtLPin_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtLWFNO_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub TxtMobile_Change()
    If IsNumeric(TxtMobile.Text) = False Then
        TxtMobile.Text = ""
    End If
End Sub


Private Sub TxtMobile_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub TxtNAdrl1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub TxtNAdrl2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub TxtNAdrl3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtnDistrict_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtNFaxNo_Change()
    If IsNumeric(txtNFaxNo.Text) = False Then
        txtNFaxNo.Text = ""
    End If
End Sub

Private Sub txtNFaxNo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtNPin_Change()
    If IsNumeric(txtNPin.Text) = False Then
        txtNPin.Text = ""
    End If
End Sub

Private Sub txtNPin_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub TxtNTelNo_Change()
    If IsNumeric(TxtNTelNo.Text) = False Then
        TxtNTelNo.Text = ""
    End If
End Sub

Private Sub TxtNTelNo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub TxtPBirth_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtPFNO_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtPtno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtQPassDate_Click()
'    If CalPass.Visible = True Then
'        CalPass.Visible = False
'    Else
'        CalPass.Visible = True
'    End If
End Sub



Private Sub txtQPassDate_LostFocus()
'    If IsDate(txtQPassDate.Text) = True And txtQPassDate.Text <> "" Then
'    Else
'        MsgBox "Not valid date", vbOKOnly + vbInformation
'        txtQPassDate.SetFocus
'    End If
End Sub

Private Sub txtRate_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtRetireDate_Click()
'        calBirth.Visible = False
'        CalJoin.Visible = False
'        CalIncriment.Visible = False
'        CalLeave.Visible = False
'        CalIncriment.Visible = False
'        CalRetire.Visible = False
'        CalRetire.Visible = True
End Sub



Private Sub txtTodtExp_Click()
    If CalTodateExp.Visible = True Then
        CalTodateExp.Visible = False
    Else
        CalTodateExp.Visible = True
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
'    If IsDate(txtRetireDate.Text) = False And txtRetireDate.Text <> "" Then
'        MsgBox "Not valid date", vbOKOnly + vbInformation
'        txtRetireDate.SetFocus
'    End If
End Sub
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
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
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


Public Function TouchValueGet() As Currency
    Dim mstr As String
    TouchValueGet = Val(Format(FindValue("Select getdate()"), "YYYYMMDDHHMM"))
End Function

Public Function ComboDataSelect(mCombo As ComboBox, mstr As String)
    Dim i As Integer, mFind  As Boolean
    mFind = False
    For i = 0 To mCombo.ListCount - 1
        mCombo.ListIndex = i
        If UCase(mCombo.Text) = UCase(mstr) Then
            mFind = True
            Exit For
        End If
    Next
    If mFind = False Then mCombo.ListIndex = -1
End Function

Private Function BlankData()
    txtCompId.Text = ""
    txtFName.Text = ""
    txtCompId.Text = ""
    LblEmpid.Caption = ""
    txtAccNo.Text = ""
    ComboDataSelect TxtBankName, ""
    txtBasic.Text = ""
    txtEmail.Text = ""
    TxtLAdrl1.Text = "": TxtLAdrl2.Text = "": TxtLAdrl3.Text = ""
    TxtNAdrl1.Text = "": TxtNAdrl2.Text = "": TxtNAdrl3.Text = ""
    txtLocalTelNo.Text = "": txtNFaxNo.Text = "": TxtLFaxNO.Text = ""
    TxtNTelNo.Text = ""
    ComboDataSelect CmbCBirth, ""
    ComboDataSelect CmbDepartment, ""
    ComboDataSelect CmbEmpType, ""
    ComboDataSelect CmbExpCity, ""
    ComboDataSelect CmbExpCountry, ""
    ComboDataSelect CmbFBirthCountry, ""
    ComboDataSelect CmbGrade, ""
    cmbLcity.Text = ""
    cmbLCountry.Text = ""
    CmbLState.Text = ""
   ' ComboDataSelect CmbNationality, ""
    cmbncity.Text = ""
    CmbnCountry.Text = ""
     CmbNState.Text = ""
    ComboDataSelect CmbPost, ""
    ComboDataSelect CmbPaymentmode, ""
    ComboDataSelect CmbPostJoin, ""
    ComboDataSelect CmbPrefix, ""
    'ComboDataSelect CmbPrevNationality, ""
    ComboDataSelect CmbQCity, ""
    ComboDataSelect CmbQCountry, ""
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

Private Sub Txttdsno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtVisa_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then CmdDeduction_Click
End Sub

Private Sub XButton1_Click()
    With FrmFind
        .Tag = "Requisation"
        .Show vbModal
        If .Tag <> "" Then
            txtReq.Text = .Tag
            Dim mRsnew As New ADODB.Recordset
            mRsnew.Open "Select * From Requisation Where Replace(convert(varchar(11),docdate,106),' ','-')+Srl ='" + txtReq.Text + "'  ", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
            If mRsnew.EOF <> True Then
                ComboDataSelect CmbPost, mRsnew!Post
                ComboDataSelect CmbShift, mRsnew!Shift
                ComboDataSelect CmbDepartment, mRsnew!Department
                CmbPost.Enabled = False
                CmbShift.Enabled = False
                CmbDepartment.Enabled = False
                
                Grid.TextMatrix(2, 3) = mRsnew!Division
                Grid.TextMatrix(3, 3) = mRsnew!DyDivision
                Grid.TextMatrix(4, 3) = mRsnew!Section
                Grid.TextMatrix(7, 3) = mRsnew!Plant
            End If
            mRsnew.Close
        Else
            txtReq.Text = ""
            CmbPost.Enabled = True
            CmbShift.Enabled = True
            CmbDepartment.Enabled = True
                
        End If
    End With
    Unload FrmFind
End Sub

Private Sub XButton2_Click()
    Dim mRow As Integer
    mRow = GridBasic.RowSel
    txtSal.Text = GridBasic.TextMatrix(mRow, 1)
    FromDate.Value = Format(GridBasic.TextMatrix(mRow, 2), "DD-MMM-YYYY")
    ToDate.Value = Format(GridBasic.TextMatrix(mRow, 3), "DD-MMM-YYYY")
End Sub

Private Sub XButton3_Click()
    Dim mRow As Integer
    mRow = GridBasic.RowSel
    If mRow = 1 Then
        GridBasic.TextMatrix(mRow, 1) = ""
        GridBasic.TextMatrix(mRow, 2) = ""
        GridBasic.TextMatrix(mRow, 3) = ""
    Else
        GridBasic.RemoveItem mRow
    End If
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


