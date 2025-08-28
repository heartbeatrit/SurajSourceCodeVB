VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmPassWord 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4515
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   7620
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Cambria"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4515
   ScaleWidth      =   7620
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox FramePassword 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   3975
      Left            =   0
      ScaleHeight     =   3975
      ScaleWidth      =   7935
      TabIndex        =   4
      Top             =   555
      Width           =   7935
      Begin VB.TextBox txtPwd 
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   4920
         PasswordChar    =   "*"
         TabIndex        =   1
         Top             =   1920
         Width           =   2175
      End
      Begin VB.TextBox txtUser 
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4920
         TabIndex        =   0
         Top             =   1440
         Width           =   2175
      End
      Begin XButtons.XButton CmdDiscard 
         Height          =   465
         Left            =   6000
         TabIndex        =   3
         Top             =   2565
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmPassWord.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   4064284
      End
      Begin XButtons.XButton cmdAccept 
         Height          =   465
         Left            =   4920
         TabIndex        =   2
         Top             =   2565
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Log IN"
         Picture         =   "FrmPassWord.frx":07BE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   4064284
      End
      Begin VB.Image Image3 
         Appearance      =   0  'Flat
         Height          =   645
         Left            =   3720
         Picture         =   "FrmPassWord.frx":0D38
         Stretch         =   -1  'True
         Top             =   360
         Width           =   765
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Enter your username"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   4800
         TabIndex        =   44
         Top             =   480
         Width           =   3015
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BackColor       =   &H00F4B977&
         BackStyle       =   0  'Transparent
         Caption         =   "and password to login."
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   4800
         TabIndex        =   43
         Top             =   840
         Width           =   2655
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Password"
         BeginProperty Font 
            Name            =   "Cambria"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   3240
         TabIndex        =   6
         Top             =   1920
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "User Name"
         BeginProperty Font 
            Name            =   "Cambria"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   3240
         TabIndex        =   5
         Top             =   1440
         Width           =   1335
      End
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00404040&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   7785
      TabIndex        =   7
      Top             =   0
      Width           =   7815
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   7065
         TabIndex        =   8
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmPassWord.frx":6EB2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2230204
      End
      Begin VB.Label Label31 
         BackStyle       =   0  'Transparent
         Caption         =   "Log In"
         BeginProperty Font 
            Name            =   "Cambria"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   375
         Left            =   120
         TabIndex        =   93
         Top             =   90
         Width           =   1695
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3855
      Left            =   0
      TabIndex        =   9
      Top             =   600
      Width           =   7575
      _ExtentX        =   13361
      _ExtentY        =   6800
      _Version        =   393216
      TabHeight       =   520
      BackColor       =   16777215
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Select &Company"
      TabPicture(0)   =   "FrmPassWord.frx":7670
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameCompany"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Picture3"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Select Period"
      TabPicture(1)   =   "FrmPassWord.frx":768C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Picture1"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Select Location/Branch"
      TabPicture(2)   =   "FrmPassWord.frx":76A8
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FrameBranch"
      Tab(2).Control(1)=   "Picture4"
      Tab(2).ControlCount=   2
      Begin VB.PictureBox Picture3 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H80000008&
         Height          =   3420
         Left            =   45
         ScaleHeight     =   3390
         ScaleWidth      =   7425
         TabIndex        =   10
         Top             =   360
         Width           =   7455
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridComp 
            Height          =   2295
            Left            =   240
            TabIndex        =   42
            Top             =   480
            Width           =   7215
            _ExtentX        =   12726
            _ExtentY        =   4048
            _Version        =   393216
            Cols            =   8
            RowHeightMin    =   400
            BackColorFixed  =   16761024
            ForeColorFixed  =   0
            BackColorBkg    =   16777215
            GridColorFixed  =   0
            GridLinesFixed  =   1
            GridLinesUnpopulated=   1
            AllowUserResizing=   3
            Appearance      =   0
            FormatString    =   "|CODE      |                      COMPANY NAME                                  |               LOGO  "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   8
            _Band(0).TextStyleBand=   0
         End
         Begin XButtons.XButton CmdCompDiscard 
            Height          =   465
            Left            =   6300
            TabIndex        =   45
            Top             =   2880
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "&Cancel"
            Picture         =   "FrmPassWord.frx":76C4
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   2426634
         End
         Begin XButtons.XButton cmdCompAccept 
            Height          =   465
            Left            =   5400
            TabIndex        =   46
            Top             =   2880
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "&Ok"
            Picture         =   "FrmPassWord.frx":7E82
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   2426634
         End
         Begin XButtons.XButton cmdAdd 
            Height          =   465
            Left            =   360
            TabIndex        =   47
            Top             =   2880
            Visible         =   0   'False
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "&Create New "
            Picture         =   "FrmPassWord.frx":8254
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   2426634
         End
         Begin XButtons.XButton CmdCompChange 
            Height          =   465
            Left            =   1560
            TabIndex        =   48
            Top             =   2880
            Visible         =   0   'False
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "C&hange"
            Picture         =   "FrmPassWord.frx":887E
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   2426634
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "The Selected Company will be the Current Working Area"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   0
            TabIndex        =   11
            Top             =   120
            Width           =   6495
         End
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H80000008&
         Height          =   3420
         Left            =   -74880
         ScaleHeight     =   3390
         ScaleWidth      =   7350
         TabIndex        =   88
         Top             =   360
         Width           =   7380
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridPerd 
            Height          =   2295
            Left            =   120
            TabIndex        =   89
            Top             =   480
            Width           =   7095
            _ExtentX        =   12515
            _ExtentY        =   4048
            _Version        =   393216
            Cols            =   8
            RowHeightMin    =   400
            BackColorFixed  =   16761024
            ForeColorFixed  =   0
            BackColorBkg    =   16777215
            GridColorFixed  =   0
            GridLinesFixed  =   1
            GridLinesUnpopulated=   1
            AllowUserResizing=   3
            Appearance      =   0
            FormatString    =   "|Year Start Date  | Year End Date   | Database Name               |"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   8
            _Band(0).TextStyleBand=   0
         End
         Begin XButtons.XButton XButton1 
            Height          =   465
            Left            =   6060
            TabIndex        =   90
            Top             =   2880
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "&Cancel"
            Picture         =   "FrmPassWord.frx":8CC0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   3736856
         End
         Begin XButtons.XButton cmdPerdAccept 
            Height          =   465
            Left            =   4920
            TabIndex        =   91
            Top             =   2880
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "&Select "
            Picture         =   "FrmPassWord.frx":947E
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   3736856
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "The Selected Period will be the Current Working Area"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   92
            Top             =   120
            Width           =   6495
         End
      End
      Begin VB.PictureBox Picture4 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H80000008&
         Height          =   3420
         Left            =   -74880
         ScaleHeight     =   3390
         ScaleWidth      =   7305
         TabIndex        =   49
         Top             =   360
         Width           =   7335
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridBranch 
            Height          =   2295
            Left            =   120
            TabIndex        =   50
            Top             =   480
            Width           =   7215
            _ExtentX        =   12726
            _ExtentY        =   4048
            _Version        =   393216
            Cols            =   8
            RowHeightMin    =   400
            BackColorFixed  =   16761024
            ForeColorFixed  =   0
            BackColorBkg    =   16777215
            GridColorFixed  =   0
            GridLinesFixed  =   1
            GridLinesUnpopulated=   1
            AllowUserResizing=   3
            Appearance      =   0
            FormatString    =   "|CODE                    | BRANCH NAME                                                          | LOGO"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   8
            _Band(0).TextStyleBand=   0
         End
         Begin XButtons.XButton CmdCancel 
            Height          =   465
            Left            =   5940
            TabIndex        =   51
            Top             =   2880
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "&Cancel"
            Picture         =   "FrmPassWord.frx":9850
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   2884008
         End
         Begin XButtons.XButton CmdSelect 
            Height          =   465
            Left            =   4800
            TabIndex        =   52
            Top             =   2880
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "&Accept"
            Picture         =   "FrmPassWord.frx":A00E
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   2884008
         End
         Begin XButtons.XButton CmdAddBranch 
            Height          =   465
            Left            =   0
            TabIndex        =   53
            Top             =   3360
            Visible         =   0   'False
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "&Create New "
            Picture         =   "FrmPassWord.frx":A3E0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   2884008
         End
         Begin XButtons.XButton cmdChange 
            Height          =   465
            Left            =   1200
            TabIndex        =   54
            Top             =   3360
            Visible         =   0   'False
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   820
            ForeColor       =   0
            Caption         =   "C&hange"
            Picture         =   "FrmPassWord.frx":AA0A
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   2884008
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "The Selected Branch will be the Current Working Area"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   55
            Top             =   120
            Width           =   6495
         End
      End
      Begin VB.Frame FrameCompany 
         Caption         =   "  Company Defination"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2895
         Left            =   120
         TabIndex        =   12
         Top             =   720
         Visible         =   0   'False
         Width           =   7335
         Begin VB.PictureBox Picture6 
            Appearance      =   0  'Flat
            BackColor       =   &H80000002&
            ForeColor       =   &H80000008&
            Height          =   420
            Left            =   0
            ScaleHeight     =   390
            ScaleWidth      =   7785
            TabIndex        =   30
            Top             =   0
            Width           =   7815
            Begin VB.Label Label29 
               BackStyle       =   0  'Transparent
               Caption         =   "Company Defination"
               BeginProperty Font 
                  Name            =   "Cambria"
                  Size            =   11.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   120
               TabIndex        =   31
               Top             =   50
               Width           =   2175
            End
         End
         Begin VB.TextBox txtCountry 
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
            Left            =   4920
            TabIndex        =   29
            Top             =   1680
            Width           =   2295
         End
         Begin VB.PictureBox Picture5 
            Appearance      =   0  'Flat
            BackColor       =   &H80000002&
            ForeColor       =   &H80000008&
            Height          =   495
            Left            =   0
            ScaleHeight     =   465
            ScaleWidth      =   7785
            TabIndex        =   26
            Top             =   3480
            Width           =   7815
            Begin XButtons.XButton CmdCompCanc 
               Height          =   465
               Left            =   6015
               TabIndex        =   27
               Top             =   0
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   820
               Caption         =   "&Cancel"
               Picture         =   "FrmPassWord.frx":AE4C
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ContainerID     =   3015576
            End
            Begin XButtons.XButton cmdCompSave 
               Height          =   465
               Left            =   4920
               TabIndex        =   28
               Top             =   0
               Width           =   1095
               _ExtentX        =   0
               _ExtentY        =   0
               Caption         =   "&Save"
               Picture         =   "FrmPassWord.frx":B60A
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ContainerID     =   3015576
            End
         End
         Begin VB.TextBox txtWeb 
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
            Left            =   1680
            TabIndex        =   25
            Top             =   3000
            Width           =   5535
         End
         Begin VB.TextBox txtEmail 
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
            Left            =   4920
            TabIndex        =   24
            Top             =   2565
            Width           =   2295
         End
         Begin VB.TextBox txtfaxno 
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
            Left            =   1680
            TabIndex        =   23
            Top             =   2565
            Width           =   2175
         End
         Begin VB.TextBox Text4 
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
            Left            =   5280
            TabIndex        =   22
            Top             =   2100
            Width           =   1935
         End
         Begin VB.TextBox Text3 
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
            Left            =   3360
            TabIndex        =   21
            Top             =   2100
            Width           =   1935
         End
         Begin VB.TextBox Text2 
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
            Left            =   1680
            TabIndex        =   20
            Top             =   2100
            Width           =   1695
         End
         Begin VB.TextBox TxtState 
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
            Left            =   1680
            TabIndex        =   19
            Top             =   1680
            Width           =   2055
         End
         Begin VB.TextBox txtpin 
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
            Left            =   4920
            TabIndex        =   18
            Top             =   1320
            Width           =   2295
         End
         Begin VB.TextBox txtcity 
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
            Left            =   1680
            TabIndex        =   17
            Top             =   1320
            Width           =   2055
         End
         Begin VB.TextBox txtadrl3 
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
            Left            =   5280
            TabIndex        =   16
            Top             =   930
            Width           =   1935
         End
         Begin VB.TextBox txtadrl2 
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
            Left            =   3360
            TabIndex        =   15
            Top             =   930
            Width           =   1935
         End
         Begin VB.TextBox txtAdrl1 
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
            Left            =   1680
            TabIndex        =   14
            Top             =   930
            Width           =   1695
         End
         Begin VB.TextBox txtCompName 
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
            Left            =   1680
            TabIndex        =   13
            Top             =   525
            Width           =   5535
         End
         Begin VB.Label Label17 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Website :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   41
            Top             =   3000
            Width           =   1215
         End
         Begin VB.Label Label16 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Email Id:"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   3960
            TabIndex        =   40
            Top             =   2565
            Width           =   735
         End
         Begin VB.Label Label15 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Fax No. :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   39
            Top             =   2565
            Width           =   1215
         End
         Begin VB.Label Label14 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Telephone Nos. :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   38
            Top             =   2160
            Width           =   1455
         End
         Begin VB.Label Label13 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Country :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   3960
            TabIndex        =   37
            Top             =   1680
            Width           =   855
         End
         Begin VB.Label Label12 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "State :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   36
            Top             =   1680
            Width           =   495
         End
         Begin VB.Label Label9 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Pin :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   3960
            TabIndex        =   35
            Top             =   1320
            Width           =   255
         End
         Begin VB.Label Label8 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "City :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   34
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label Label7 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Address :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   33
            Top             =   960
            Width           =   1455
         End
         Begin VB.Label Label6 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Company Name : -"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   32
            Top             =   525
            Width           =   1455
         End
      End
      Begin VB.Frame FrameBranch 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "  Company Defination"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   2775
         Left            =   -74880
         TabIndex        =   56
         Top             =   480
         Visible         =   0   'False
         Width           =   7335
         Begin VB.TextBox txtBranchName 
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
            Left            =   1680
            TabIndex        =   76
            Top             =   645
            Width           =   2775
         End
         Begin VB.TextBox txtBAdrl1 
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
            Left            =   1680
            TabIndex        =   75
            Top             =   1050
            Width           =   1695
         End
         Begin VB.TextBox txtBAdrl2 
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
            Left            =   3360
            TabIndex        =   74
            Top             =   1050
            Width           =   1935
         End
         Begin VB.TextBox txtBAdrl3 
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
            Left            =   5280
            TabIndex        =   73
            Top             =   1050
            Width           =   1935
         End
         Begin VB.TextBox txtBCity 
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
            Left            =   1680
            TabIndex        =   72
            Top             =   1440
            Width           =   2175
         End
         Begin VB.TextBox txtBPin 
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
            Left            =   4920
            TabIndex        =   71
            Top             =   1440
            Width           =   2295
         End
         Begin VB.TextBox TxtBState 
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
            Left            =   1680
            TabIndex        =   70
            Top             =   1800
            Width           =   2175
         End
         Begin VB.TextBox TxtBTel1 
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
            Left            =   1680
            TabIndex        =   69
            Top             =   2220
            Width           =   1695
         End
         Begin VB.TextBox TxtBTel2 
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
            Left            =   3360
            TabIndex        =   68
            Top             =   2220
            Width           =   1935
         End
         Begin VB.TextBox TxtBTel3 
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
            Left            =   5280
            TabIndex        =   67
            Top             =   2220
            Width           =   1935
         End
         Begin VB.TextBox txtBFaxNo 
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
            Left            =   1680
            TabIndex        =   66
            Top             =   2685
            Width           =   2175
         End
         Begin VB.TextBox txtBEmail 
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
            Left            =   4920
            TabIndex        =   65
            Top             =   2685
            Width           =   2295
         End
         Begin VB.TextBox txtBWebSite 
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
            Left            =   1680
            TabIndex        =   64
            Top             =   3120
            Width           =   2175
         End
         Begin VB.PictureBox Picture8 
            Appearance      =   0  'Flat
            BackColor       =   &H80000002&
            ForeColor       =   &H80000008&
            Height          =   495
            Left            =   0
            ScaleHeight     =   465
            ScaleWidth      =   7785
            TabIndex        =   61
            Top             =   3480
            Width           =   7815
            Begin XButtons.XButton CmdBranchCanc 
               Height          =   465
               Left            =   6015
               TabIndex        =   62
               Top             =   0
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   820
               Caption         =   "&Cancel"
               Picture         =   "FrmPassWord.frx":BB5C
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ContainerID     =   3278036
            End
            Begin XButtons.XButton CmdBranchSave 
               Height          =   465
               Left            =   4920
               TabIndex        =   63
               Top             =   0
               Width           =   1095
               _ExtentX        =   0
               _ExtentY        =   0
               Caption         =   "&Save"
               Picture         =   "FrmPassWord.frx":C31A
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ContainerID     =   3278036
            End
         End
         Begin VB.TextBox TxtBCountry 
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
            Left            =   4920
            TabIndex        =   60
            Top             =   1800
            Width           =   2295
         End
         Begin VB.PictureBox Picture7 
            Appearance      =   0  'Flat
            BackColor       =   &H80000002&
            ForeColor       =   &H80000008&
            Height          =   500
            Left            =   0
            ScaleHeight     =   465
            ScaleWidth      =   7785
            TabIndex        =   58
            Top             =   0
            Width           =   7815
            Begin VB.Label Label28 
               BackStyle       =   0  'Transparent
               Caption         =   "Branch Defination"
               BeginProperty Font 
                  Name            =   "Cambria"
                  Size            =   11.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   120
               TabIndex        =   59
               Top             =   45
               Width           =   3615
            End
         End
         Begin VB.TextBox txtBCode 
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
            Left            =   5640
            MaxLength       =   6
            TabIndex        =   57
            Top             =   645
            Width           =   1575
         End
         Begin VB.Label Label27 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Branch Name : -"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   87
            Top             =   645
            Width           =   1455
         End
         Begin VB.Label Label26 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Address :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   86
            Top             =   1080
            Width           =   1455
         End
         Begin VB.Label Label25 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "City :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   85
            Top             =   1440
            Width           =   1095
         End
         Begin VB.Label Label24 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Pin :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   3960
            TabIndex        =   84
            Top             =   1440
            Width           =   255
         End
         Begin VB.Label Label23 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "State :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   83
            Top             =   1800
            Width           =   495
         End
         Begin VB.Label Label22 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Country :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   3960
            TabIndex        =   82
            Top             =   1800
            Width           =   855
         End
         Begin VB.Label Label21 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Telephone Nos. :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   81
            Top             =   2280
            Width           =   1455
         End
         Begin VB.Label Label20 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Fax No. :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   80
            Top             =   2685
            Width           =   1215
         End
         Begin VB.Label Label19 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Email Id:"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   3960
            TabIndex        =   79
            Top             =   2685
            Width           =   735
         End
         Begin VB.Label Label18 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Website :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   78
            Top             =   3120
            Width           =   1215
         End
         Begin VB.Label Label30 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Code :"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   4560
            TabIndex        =   77
            Top             =   645
            Width           =   615
         End
      End
   End
End
Attribute VB_Name = "FrmPassWord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mUserComp As String, gBranch As String, gDataBaseGenStr As String, gDataBaseGen As String, gDataBase As String
Public mSqlServer As String, gSQLServer As String, gHWSERial As String
Public xLib As New TfatStdLib
Public gUser As String, mCompCode As String
Dim cnn As New ADODB.Connection
Public mD As String
Public Sub cmdAccept_Click()
    If FindData(gDataBaseGenStr + "TfatPass", "Ids", "Ids='" + txtUser.Text + "'") = "" Then
        MsgBox "User Name is wrong", vbCritical, "Tfat"
        txtUser.SetFocus
        Exit Sub
    End If
   ' txtPwd.Text = xLib.DeCrypt("780761980651701591021161980161701001380980380280801790980001080380801201880511601280901511080380880380601880411980280011741401431601101780711880361280")
    txtPwd.Text = xLib.DeCrypt(FindData(gDataBaseGenStr + "TfatPass", "PassWords", "Ids='" + txtUser.Text + "'"))
    
    If txtPwd.Text <> xLib.DeCrypt(FindData(gDataBaseGenStr + "TfatPass", "PassWords", "Ids='" + txtUser.Text + "'")) Then
        MsgBox "Password is wrong", vbCritical, "Tfat"
        txtPwd.SetFocus
        Exit Sub
    End If
   ' lblLogin.Visible = False
   ' lblcomp.Visible = True
   ' SSTab1.Tab = 0
    'Picture1.Visible = False
    'Picture9.Visible = True
    'picHeader.Visible = False
   ' Picture2.Visible = True
'    Dim mField As String
'    mField = Left(WeekdayName(Weekday(Now)), 3)
'
'    If FindValue("Select " + mField + " From " + gDataBaseGenStr + "TfatPass Where ids='" + txtUser.Text + "'") = False Then
'        MsgBox "You can not log in on " + WeekdayName(Weekday(Now)) + "", vbCritical, "Payroll"
'        Exit Sub
'    End If
'    If FindValue("Select Locked From " + gDataBaseGenStr + "TfatPass Where ids='" + txtUser.Text + "'") = True Then
'        MsgBox "Your Id is locked", vbCritical, "Payroll"
'        Exit Sub
'    End If
'    If DateValue(Format(FindValue("Select Expiry From " + gDataBaseGenStr + "TfatPass Where ids='" + txtUser.Text + "'"), "DD/MM/YYYY")) <= DateValue(Format(Now, "DD/MM/YYYY")) Then
'        MsgBox "Log in Expire", vbCritical, "Payroll"
'        Exit Sub
'    End If
    
    gUser = FindData(gDataBaseGenStr + "TfatPass", "Ids", "Ids='" + txtUser.Text + "'")
    FramePassword.Visible = False
    SSTab1.TabVisible(1) = False
    SSTab1.TabEnabled(1) = False
    CompCollect
    'FrmPassWord.Height = 5070
End Sub
Private Sub cmdAdd_Click()
    If FrameCompany.Visible = True Then
        FrameCompany.Visible = False
    Else
        FrameCompany.Visible = True
    End If
End Sub
Private Sub CmdAddBranch_Click()
    If FrameBranch.Visible = True Then
        FrameBranch.Visible = False
    Else
        FrameBranch.Visible = True
    End If
End Sub
Private Sub CmdBranchCanc_Click()
    FrameBranch.Visible = False
End Sub
'Private Sub CmdBranchSave_Click()
'      Dim rsAtten As New ADODB.Recordset
'      If FindValuenTfatSet("Select Name From TfatBranch Where Name = '" + txtBranchName.Text + "'") <> "" Then
'            Xmain.gsDbSet.Execute "Delete From TfatBranch Where Name = '" + txtBranchName.Text + "'"
'      End If
'      If FindValuenTfatSet("Select Name From TfatBranch Where Code = '" + txtBCode.Text + "'") <> "" Then
'            Xmain.gsDbSet.Execute "Delete From TfatBranch Where Code = '" + txtBCode.Text + "'"
'      End If
'      OpenRsAddnTfatset rsAtten, "TfatBranch"
'            With rsAtten
'                .AddNew
'                NullValueCheck rsAtten
'                !Code = txtBCode.Text
'                !Name = txtBranchName.Text
'                !Addrl1 = txtBAdrl1.Text
'                !Addrl2 = txtBAdrl2.Text
'                !Addrl3 = txtBAdrl3.Text
'                If FindValuenTfatSet("Select Code From TfatState Where Name = '" + TxtBState.Text + "'") = "" Then
'                    Dim rsAtten1 As New ADODB.Recordset
'                    OpenRsAddnTfatset rsAtten1, "TfatState"
'                    With rsAtten1
'                        .AddNew
'                        NullValueCheck rsAtten
'                        !Name = TxtBState.Text
'                        !Code = FindValuenTfatSet("Select Max(isnull(Code,0))+1 From TfatState")
'                        .Update
'                    End With
'                    rsAtten1.Close
'                End If
'                !AState = FindValuenTfatSet("Select Code From TfatState Where Name = '" + TxtBState.Text + "'")
'                !aCountry = TxtBCountry.Text
'                !ACity = txtBCity.Text
'                !AFax = txtBFaxNo.Text
'                !Apin = txtBPin.Text
'                !Atel1 = TxtBTel1.Text
'                !ATel2 = TxtBTel2.Text
'                !ATel3 = TxtBTel3.Text
'                !Email = txtBEmail.Text
'                !Www = txtBWebSite.Text
'                !COmpCode = mCompCode
'                !Authids = UCase(FrmPassWord.gUser)
'                .Update
'            End With
'      rsAtten.Close
'      FrameBranch.Visible = False
'      BranchCollect
'End Sub
Private Sub cmdCancel_Click()
    Me.Tag = ""
    Me.Hide
End Sub
'Private Sub cmdChange_Click()
'    If FrameBranch.Visible = True Then
'        FrameBranch.Visible = False
'    Else
'        Dim mRow As Integer, mCol As Integer
'        mRow = GridBranch.RowSel
'        mCol = GridBranch.ColSel
'        'If FindValue("Select Name From Tfatbranch Where Name = '" + GridBranch.TextMatrix(mRow, 2) + "' And CompCode = '" + mCompCode + "'") <> "" Then
'        Dim mRs As New ADODB.Recordset
'        mRs.Open "Select * From Tfatbranch Where Name = '" + GridBranch.TextMatrix(mRow, 2) + "' And CompCode = '" + mCompCode + "'", Xmain.gsDbSet, adOpenDynamic, adLockReadOnly
'        If mRs.EOF <> True Then
'            txtBCode.Text = mRs!Code
'            txtBranchName.Text = mRs!Name
'            txtBAdrl1.Text = mRs!Addrl1
'            txtBAdrl2.Text = mRs!Addrl2
'            txtBAdrl3.Text = mRs!Addrl3
'            TxtBState.Text = FindValuenTfatSet("Select Name From TfatState Where Code = '" + mRs!AState + "'")
'            TxtBCountry.Text = mRs!aCountry
'            txtBCity.Text = mRs!ACity
'            txtBFaxNo.Text = mRs!AFax
'            txtBPin.Text = mRs!Apin
'            TxtBTel1.Text = mRs!Atel1
'            TxtBTel2.Text = mRs!ATel2
'            TxtBTel3.Text = mRs!ATel3
'            txtBEmail.Text = mRs!Email
'            txtBWebSite.Text = mRs!Www
'            FrameBranch.Visible = True
'        Else
'            FrameBranch.Visible = False
'        End If
'        mRs.Close
'    End If
'End Sub

Private Sub cmdClose_Click()
    Unload FrmPassWord
    Unload FrmMain
End Sub

Private Sub cmdCompAccept_Click()
'    Frame1.Visible = False
'    FrameBranch.Visible = True
   ' lblcomp.Visible = False
   ' lblBranch.Visible = True
    
    mCompCode = GridComp.TextMatrix(GridComp.RowSel, 1)
    If mCompCode = "" Then Exit Sub
    PeriodCollect
    SSTab1.TabEnabled(1) = True
    SSTab1.TabVisible(1) = True
    SSTab1.Tab = 1
   ' Picture9.Visible = False
    'Picture10.Visible = True
End Sub

Private Sub CmdCompCanc_Click()
    FrameCompany.Visible = False
End Sub

'Private Sub CmdCompChange_Click()
'    If FrameCompany.Visible = True Then
'        FrameCompany.Visible = False
'    Else
'        Dim mRow As Integer, mCol As Integer
'        mRow = GridComp.RowSel
'        mCol = GridComp.ColSel
'        'If FindValue("Select Name From Tfatbranch Where Name = '" + GridBranch.TextMatrix(mRow, 2) + "' And CompCode = '" + mCompCode + "'") <> "" Then
'        Dim mRs As New ADODB.Recordset
'        mRs.Open "Select * From TfatComp Where Name = '" + GridComp.TextMatrix(mRow, 2) + "' ", Xmain.gsDbSet, adOpenDynamic, adLockReadOnly
'        If mRs.EOF <> True Then
'            mCompCode = mRs!Code
'            txtCompName.Text = mRs!Name
'            txtAdrl1.Text = mRs!Adrl1
'            txtadrl2.Text = mRs!Adrl2
'            txtadrl3.Text = mRs!Adrl3
'            TxtState.Text = FindValuenTfatSet("Select Name From TfatState Where Code = '" + mRs!State + "'")
'            txtCountry.Text = mRs!Country
'            txtcity.Text = mRs!City
'            txtfaxno.Text = mRs!Fax
'            txtpin.Text = mRs!Pin
'            Text2.Text = mRs!Tel1
'            Text3.Text = mRs!Tel2
'            Text4.Text = mRs!Tel3
'            txtEmail.Text = mRs!Email
'            txtWeb.Text = mRs!Www
'            FrameCompany.Visible = True
'        Else
'            FrameCompany.Visible = False
'        End If
'        mRs.Close
'    End If
'
'End Sub

Private Sub CmdCompDiscard_Click()
    Me.Tag = ""
    Unload Me
End Sub

'Private Sub cmdCompSave_Click()
'    Dim rsAtten As New ADODB.Recordset
'      If FindValuenTfatSet("Select Name From Tfatcomp Where Name = '" + txtCompName.Text + "'") <> "" Then
'            Xmain.gsDbSet.Execute "Delete From Tfatcomp where Name = '" + txtCompName.Text + "'"
'      End If
'      If FindValuenTfatSet("Select Name From Tfatcomp Where Code = '" + mCompCode + "'") <> "" Then
'            Xmain.gsDbSet.Execute "Delete From Tfatcomp where Code = '" + mCompCode + "'"
'      End If
'      OpenRsAddnTfatset rsAtten, "TfatComp"
'            With rsAtten
'                .AddNew
'                NullValueCheck rsAtten
'                !Code = FindValuenTfatSet("Select Isnull(Max(isnull(Code,0)),0)+1 From Tfatcomp")
'                !Name = txtCompName.Text
'                !Adrl1 = txtAdrl1.Text
'                !Adrl2 = txtadrl2.Text
'                !Adrl3 = txtadrl3.Text
'                If FindValuenTfatSet("Select Code From TfatState Where Name = '" + TxtState.Text + "'") = "" Then
'                    Dim rsAtten1 As New ADODB.Recordset
'                    OpenRsAddnTfatset rsAtten1, "TfatState"
'                    With rsAtten1
'                        .AddNew
'                        NullValueCheck rsAtten
'                        !Name = TxtState.Text
'                        !Code = FindValuenTfatSet("Select Max(isnull(Code,0))+1 From TfatState")
'                        .Update
'                    End With
'                    rsAtten1.Close
'                End If
'                !State = FindValuenTfatSet("Select Code From TfatState Where Name = '" + TxtState.Text + "'")
'                !Country = txtCountry.Text
'                !City = txtcity.Text
'                !Fax = txtfaxno.Text
'                !Pin = txtpin.Text
'                !Tel1 = Text2.Text
'                !Tel2 = Text3.Text
'                !Tel3 = Text4.Text
'                !Email = txtEmail.Text
'                !Www = txtWeb.Text
'                !Authids = UCase(FrmPassWord.gUser)
'                .Update
'            End With
'      rsAtten.Close
'      FrameCompany.Visible = False
'      CompCollect
'End Sub

Private Sub cmdDiscard_Click()
    Me.Tag = ""
    Me.Hide
    Unload Me
    Unload FrmMain
End Sub

Private Sub cmdPerdAccept_Click()
  '  lblcomp.Visible = False
  '  lblBranch.Visible = True
    mD = GridPerd.TextMatrix(GridPerd.RowSel, 3)
    If mD = "" Then Exit Sub
    DatabaseCollect
    BranchCollect
    SSTab1.TabEnabled(2) = True
    SSTab1.TabVisible(2) = True
    SSTab1.Tab = 2
    'FrmMain.Show
End Sub

Private Sub cmdSelect_Click()
'    If gBranch = "" Then
'        gBranch = FindData(gDataBaseGenStr + "TfatBranch", "Code", "Name='" + tvwBranch.SelectedItem.Text + "'")
'        'gBranchName = tvwBranch.SelectedItem.Text
'    End If
'    If gBranch = "" Then Exit Sub
'    'FrmReport.gBranch = gBranch
'    'FrmReport.Show
'    'FrmOpening.gBranch = gBranch
'    'FrmOpening.Show
'    'FrmEmployee.gBranch = gBranch
'    'FrmEmployee.gUser = gUser
'    'frmAUpdate.Show
'    'frmAUpdate.Show
'    FrmEmployee.gBranch = gBranch
'    FrmMain.Show
'    Me.Tag = "S"
'    Me.Hide
    Dim mRow As Integer
    mRow = GridBranch.RowSel
    gBranch = GridBranch.TextMatrix(mRow, 1)
    If gBranch = "" Then Exit Sub
    Unload FrmPassWord
    'FrmOpeningERP.Show
    gUser = FrmPassWord.gUser
    FrmMain.Show
    FrmMain.StatusBar1.Panels(1).Text = "Branch :- " + gBranch + ""
    FrmMain.StatusBar1.Panels(2).Text = "User :- " + gUser + ""
    FrmMain.StatusBar1.Panels(3).Text = "Company :- " + FrmPassWord.mD + ""
    
    'FrmMain.Toolbar1.Visible = True
End Sub

Private Sub Form_Load()
    FormSetup Me, False
  '  lblLogin.Visible = True
    GridBranch.Cols = 4
    GridComp.Cols = 4
    gBranch = "HO0000"
    cnn.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset, mPWD As String
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", cnn, adOpenStatic, adLockReadOnly, adCmdText
    If rsmain.EOF = False Then
        gDataBase = rsmain.Fields("databasename")
        gDataBaseGen = rsmain.Fields("nTfatset")
        gDataBaseGenStr = rsmain.Fields("nTfatset") + ".dbo."
        mSqlServer = rsmain.Fields("servername")
        gSQLServer = mSqlServer
        'gBranch = rsmain.Fields("branch")
        gHWSERial = rsmain!HWSerial
        mPWD = IIf(IsNull(rsmain!Password) = True, "", rsmain!Password)
    End If
    rsmain.Close
    cnn.Close
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password='" & mPWD & "';server=" + mSqlServer + ";Initial Catalog=" + gDataBaseGen
    'FromDate.Value = Now
    'ToDate.Value = Now
    cnn.ConnectionString = mconnstr
    cnn.Open
    cnn.CommandTimeout = 500
End Sub
'
'Private Sub BranchCollect()
'    Dim mUserBranch As String
'    If UCase(gUser) = "SUPER" Then mUserComp = FindValue("Select Code From " + gDataBaseGenStr + "TfatComp Where name = '" + TreeViewCompany.SelectedItem.Text + "'")
'
'    FrmReport.gDataBase = FindValue("Select DatabaseName From TfatPerd Where Code in (Select Code From " + gDataBaseGenStr + "TfatComp Where name = '" + TreeViewCompany.SelectedItem.Text + "')")
'    If UCase(gUser) <> "SUPER" Then
'        Dim rsUser As New ADODB.Recordset
'        If Trim(Dir(App.Path + "\TfatVisual.Inf")) <> "" Then
'            OpenRsView rsUser, gDataBaseGenStr + "TfatBranch", "CharIndex('" + gUser + "',Users)<>0 And CompCode in  (" + mUserComp + ") ", "Code"
'        Else
'            OpenRsView rsUser, gDataBaseGenStr + "TfatUseropt", "IDs='" + gUser + "'", "Distinct Branch"
'        End If
'
'        If rsUser.EOF = False Then
'            rsUser.MoveFirst
'            Do While rsUser.EOF = False
'                mUserBranch = mUserBranch + "'" + rsUser!Code + "',"
'                rsUser.MoveNext
'            Loop
'        End If
'        rsUser.Close
'        If mUserBranch = "" Then
'            MsgBox "You have no right's in any branch", vbOKOnly + vbInformation
'            Exit Sub
'        End If
'        mUserBranch = Mid(mUserBranch, 1, Len(mUserBranch) - 1)
'    End If
'
'    tvwBranch.Nodes.Clear
'    Dim mBranch As String, Rootitem As Node, mSno As Integer, mRoot As Integer
'    Dim mStr As String
'    mRoot = 0
'
'    'mBranch = ReadFile(App.Path + "\NatureActive.Inf")
'    Dim mBranchArr() As String, i As Integer
'    mBranchArr = Split(mBranch, "#")
'    If mBranch <> "" Then
'        mBranch = ""
'        For i = 0 To UBound(mBranchArr())
'            If Trim(mBranchArr(i)) <> "" Then
'                mBranch = mBranch + "'" + mBranchArr(i) + "',"
'            End If
'        Next
'        If mBranch <> "" Then mBranch = Mid(mBranch, 1, Len(mBranch) - 1)
'    End If
'
'    'mRoot = mRoot + 1
'    'Set Rootitem = tvwBranch.Nodes.Add(, , "root" + Trim(Str(mRoot)), "Location", 1)
'
'    If InStr(mBranch, "#") <> 0 Then mBranch = Mid(mBranch, 2)
'    Dim rsBranch As New ADODB.Recordset
'    rsBranch.CursorLocation = adUseClient
'    If UCase(gUser) <> "SUPER" Then
'        If InStr(UCase(mUserBranch), "ALL") <> 0 Then
'            rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch Where CompCode in  (" + mUserComp + ") order by Name", cnn, adOpenStatic, adLockReadOnly, adCmdText
'        Else
'            rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch Where CompCode in  (" + mUserComp + ")  order by Name", cnn, adOpenStatic, adLockReadOnly, adCmdText
'        End If
'    Else
'        rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch Where CompCode in  (" + mUserComp + ") order by Name", cnn, adOpenStatic, adLockReadOnly, adCmdText
'        'rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch Where CompCode in  ('001') order by Name", cnn, adOpenStatic, adLockReadOnly, adCmdText
'    End If
'    If rsBranch.EOF = False Then
'        rsBranch.MoveFirst
'        mStr = rsBranch.Fields("name")
'        With tvwBranch.Nodes
'            Do Until rsBranch.EOF
'                Set Rootitem = .Add("root" + Trim(Str(mRoot)), tvwChild, , rsBranch.Fields("name"), 2)
'                rsBranch.MoveNext
'            Loop
'        End With
'    End If
'    rsBranch.Close
'
'    For i = 1 To tvwBranch.Nodes.Count
'        tvwBranch.Nodes.Item(i).Selected = True
'        Next
'    tvwBranch.SetFocus
'End Sub



Private Sub s_Click()

End Sub



Private Sub GridBranch_DblClick()
    cmdSelect_Click
End Sub

Private Sub GridBranch_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdSelect_Click
    End If
End Sub

Private Sub GridComp_DblClick()
    cmdCompAccept_Click
End Sub

Private Sub GridComp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdCompAccept_Click
    End If
End Sub


Private Sub GridPerd_Click()
    cmdPerdAccept_Click
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
    If PreviousTab = 0 Then
       ' lblBranch.Visible = True
        'lblcomp.Visible = False
      '  Picture10.Visible = True
    Else
       ' lblBranch.Visible = False
       ' lblcomp.Visible = True
       ' Picture9.Visible = True
    End If
End Sub

Private Sub SSTab1_DblClick()
'    If SSTab1.TabVisible(1) = False Then
'        lblBranch.Visible = False
'        lblcomp.Visible = True
'    Else
'        lblBranch.Visible = True
'        lblcomp.Visible = False
'    End If
    
End Sub

Private Sub txtPWD_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If KeyAscii = 13 Then cmdAccept.SetFocus
End Sub

Private Sub txtUser_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
    '   SendKeys "{Tab}"
        txtPwd.SetFocus
    End If
End Sub
'Private Sub CompCollect()
'    If UCase(gUser) <> "SUPER" Then
'        Dim rsUser As New ADODB.Recordset
'        If Trim(Dir(App.Path + "\TfatVisual.Inf")) <> "" Then
'            OpenRsView rsUser, gDataBaseGenStr + "TfatComp", "CharIndex('" + gUser + "',Users)<>0", "Code"
'        Else
'            OpenRsView rsUser, gDataBaseGenStr + "TfatUseropt", "IDs='" + gUser + "'", "Distinct Branch"
'        End If
'
'        If rsUser.EOF = False Then
'            rsUser.MoveFirst
'            Do While rsUser.EOF = False
'                mUserComp = mUserComp + "'" + rsUser!Code + "',"
'                rsUser.MoveNext
'            Loop
'        End If
'        rsUser.Close
'        If mUserComp = "" Then Exit Sub
'        mUserComp = Mid(mUserComp, 1, Len(mUserComp) - 1)
'    End If
'
'   ' TreeViewCompany.Nodes.Clear
'   ' TreeViewCompany.ImageList ImageList1
'    Dim mCompany As String, Rootitem As Node, mSno As Integer, mRoot As Integer
'    Dim mStr As String
'    mRoot = 0
'
''    'mBranch = ReadFile(App.Path + "\NatureActive.Inf")
''    Dim mCompArr() As String, i As Integer
''    mCompArr = Split(mCompany, "#")
''    If mCompany <> "" Then
''        mCompany = ""
''        For i = 0 To UBound(mCompArr())
''            If Trim(mCompArr(i)) <> "" Then
''                mCompany = mCompany + "'" + mCompArr(i) + "',"
''            End If
''        Next
''        If mCompany <> "" Then mCompany = Mid(mCompany, 1, Len(mCompany) - 1)
''    End If
''
'    mRoot = mRoot + 1
'    Set Rootitem = TreeViewCompany.Nodes.Add(, , "root" + Trim(Str(mRoot)), "Company", 1)
'    If InStr(mCompany, "#") <> 0 Then mCompany = Mid(mCompany, 2)
'    Dim rsComp As New ADODB.Recordset
'    rsComp.CursorLocation = adUseClient
'    If UCase(gUser) <> "SUPER" Then
'        If InStr(UCase(mUserComp), "ALL") <> 0 Then
'            rsComp.Open "Select Name from " + gDataBaseGenStr + "TfatComp " + IIf(mUserComp <> "", " Where Code in (" + mUserComp + ")", "") + " order by Name", cnn, adOpenStatic, adLockReadOnly, adCmdText
'        Else
'            rsComp.Open "Select Name from " + gDataBaseGenStr + "TfatComp " + IIf(mUserComp <> "", " Where Code in (" + mUserComp + ")", "") + " order by Name", cnn, adOpenStatic, adLockReadOnly, adCmdText
'        End If
'    Else
'        rsComp.Open "Select Name from " + gDataBaseGenStr + "TfatComp order by Name", cnn, adOpenStatic, adLockReadOnly, adCmdText
'    End If
'    If rsComp.EOF = False Then
'        rsComp.MoveFirst
'        mStr = rsComp.Fields("name")
'        With TreeViewCompany.Nodes
'            Do Until rsComp.EOF
'                   Set Rootitem = .Add("root" + Trim(Str(mRoot)), tvwChild, , rsComp.Fields("name"), 2)
'                   '.Add rsComp.Fields("name")
'                rsComp.MoveNext
'            Loop
'        End With
'    End If
'    rsComp.Close
'    Dim i As Integer
'    For i = 1 To TreeViewCompany.Nodes.Count
'       TreeViewCompany.Nodes.Item(i).Selected = True
'    Next
'    TreeViewCompany.SetFocus
'End Sub

Public Function FindValue(ByVal msqlstr As String)
    Dim Rs As New ADODB.Recordset
    FindValue = ""
    Rs.CursorLocation = adUseClient
    Rs.Open msqlstr, cnn, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
        FindValue = Rs.Fields(0)
    End If
    Rs.Close
End Function
'Public Function FindValuenTfatSet(ByVal mSqlStr As String)
'    Dim Rs As New ADODB.Recordset
'    FindValuenTfatSet = ""
'    Rs.CursorLocation = adUseClient
'    Rs.Open mSqlStr, Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
'    If Rs.EOF = False Then
'        FindValuenTfatSet = Rs.Fields(0)
'    End If
'    Rs.Close
'End Function

Public Function FindData(mTable As String, mField As String, Optional mCond As String = "", Optional mDataType As String = "T", Optional msqlstr As String = "", Optional mTSGeneral As Boolean = False)
    If mDataType = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mTable = "TSGeneral.Dbo." + mTable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(msqlstr <> "", msqlstr, "Select " + mField + " from " + mTable + IIf(mCond <> "", " Where " + mCond, "")), cnn, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
End Function

'Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
'    xDb.CursorLocation = adUseClient
'    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
'End Function
'Public Function OpenRsAddnTfatset(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
'    xDb.CursorLocation = adUseClient
'    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbSet, adOpenKeyset, adLockPessimistic, adCmdText
'End Function
Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal msqlstr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(msqlstr) <> "", msqlstr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), cnn, adOpenStatic, adLockReadOnly, adCmdText
End Function

Private Sub BranchCollect()
    Dim mUserBranch As String
    Dim mRow As Integer
    mRow = GridBranch.RowSel
    
    If UCase(gUser) <> "SUPER" Then
        Dim rsUser As New ADODB.Recordset
        If Trim(Dir(App.Path + "\TfatVisual.Inf")) <> "" Then
            OpenRsView rsUser, gDataBaseGenStr + "TfatBranch", "CharIndex('" + gUser + "',Users)<>0  And CompCode = '" + GridComp.TextMatrix(mRow, 1) + "'", "Code"
        Else
            OpenRsView rsUser, gDataBaseGenStr + "TfatUseropt", "IDs='" + gUser + "'", "Distinct Branch"
        End If
        
        If rsUser.EOF = False Then
            rsUser.MoveFirst
            Do While rsUser.EOF = False
                mUserBranch = mUserBranch + "'" + rsUser!Code + "',"
                rsUser.MoveNext
            Loop
        End If
        rsUser.Close
        If mUserBranch = "" Then Exit Sub
        mUserBranch = Mid(mUserBranch, 1, Len(mUserBranch) - 1)
    End If
    
    GridBranch.Clear
    Dim mBranch As String, Rootitem As Node, mSno As Integer, mRoot As Integer
    Dim mStr As String
    mRoot = 0
    
    'mBranch = ReadFile(App.Path + "\NatureActive.Inf")
    Dim mBranchArr() As String, i As Integer
    mBranchArr = Split(mBranch, "#")
    If mBranch <> "" Then
        mBranch = ""
        For i = 0 To UBound(mBranchArr())
            If Trim(mBranchArr(i)) <> "" Then
                mBranch = mBranch + "'" + mBranchArr(i) + "',"
            End If
        Next
        If mBranch <> "" Then mBranch = Mid(mBranch, 1, Len(mBranch) - 1)
    End If
    
    mRoot = mRoot + 1
    'Set Rootitem = tvwBranch.Nodes.Add(, , "root" + Trim(Str(mRoot)), "Bussiness Location", 3)
    If InStr(mBranch, "#") <> 0 Then mBranch = Mid(mBranch, 2)
    Dim rsbranch As New ADODB.Recordset
    rsbranch.CursorLocation = adUseClient
    If UCase(gUser) <> "SUPER" Then
        If InStr(UCase(mUserBranch), "ALL") <> 0 Then
            rsbranch.Open "Select Code,Name from " + gDataBaseGenStr + "TfatBranch Where CompCode = '" + mCompCode + "'" + IIf(mBranch <> "", " And  Code in (" + mBranch + ")  ", "") + " order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rsbranch.Open "Select Code,Name from " + gDataBaseGenStr + "TfatBranch Where CompCode = '" + mCompCode + "'" + IIf(mBranch <> "", " And  Code in (" + mUserBranch + ") ", "") + " order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    Else
        rsbranch.Open "Select Code,Name from " + gDataBaseGenStr + "TfatBranch Where CompCode = '" + mCompCode + "'" + IIf(mBranch <> "", " And Code in (" + mBranch + ") ", "") + " order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    End If
   ' Dim i As Integer
    i = 1
    GridBranch.Rows = 2
    GridBranch.TextMatrix(0, 1) = "CODE "
    GridBranch.TextMatrix(0, 2) = "BRANCH NAME "
    GridBranch.TextMatrix(0, 3) = " "
    If rsbranch.EOF = False Then
        rsbranch.MoveFirst
        mStr = rsbranch.Fields("name")
        'With tvwBranch.Nodes
            Do Until rsbranch.EOF
                'Set Rootitem = .Add("root" + Trim(Str(mRoot)), tvwChild, , rsBranch.Fields("name"), 2)
                GridBranch.TextMatrix(i, 1) = rsbranch!Code
                GridBranch.TextMatrix(i, 2) = rsbranch!Name
                i = i + 1
                GridBranch.Rows = GridBranch.Rows + 1
                rsbranch.MoveNext
            Loop
        'End With
    End If
    rsbranch.Close
    If GridBranch.Rows <> 2 Then GridBranch.Rows = GridBranch.Rows - 1
    GridBranch.SetFocus
End Sub


Private Sub PeriodCollect()
    Dim mUserBranch As String
    Dim mRow As Integer
    mRow = GridBranch.RowSel
    Dim rsbranch As New ADODB.Recordset, i As Integer, mStr As String
    rsbranch.Open "Select StartDate,Lastdate,Databasename from " + gDataBaseGenStr + "TfatPerd Where Code = '" + mCompCode + "' Order By Startdate", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    i = 1
    
    GridPerd.Rows = 2
    GridPerd.Cols = 4
    GridPerd.TextMatrix(0, 1) = "Year Start Date "
    GridPerd.TextMatrix(0, 2) = "Year End Date"
    GridPerd.TextMatrix(0, 3) = "Database Name "
    If rsbranch.EOF = False Then
        rsbranch.MoveFirst
      '  mstr = rsbranch.Fields("name")
            Do Until rsbranch.EOF
                GridPerd.TextMatrix(i, 1) = Format(rsbranch!StartDate, "DD/MM/YYYY")
                GridPerd.TextMatrix(i, 2) = Format(rsbranch!LastDate, "DD/MM/YYYY")
                GridPerd.TextMatrix(i, 3) = rsbranch!DatabaseName
                
                i = i + 1
                GridPerd.Rows = GridPerd.Rows + 1
                rsbranch.MoveNext
            Loop
    End If
    rsbranch.Close
    If GridPerd.Rows <> 2 Then GridPerd.Rows = GridPerd.Rows - 1
    GridPerd.SetFocus
End Sub



Private Sub CompCollect()
    If UCase(gUser) <> "SUPER" Then
        Dim rsUser As New ADODB.Recordset
        If Trim(Dir(App.Path + "\TfatVisual.Inf")) <> "" Then
            OpenRsView rsUser, "TfatComp", "CharIndex('" + gUser + "',Users)<>0", "Code"
        Else
            OpenRsView rsUser, "TfatUseropt", "IDs='" + gUser + "'", "Distinct Branch"
        End If
        
        If rsUser.EOF = False Then
            rsUser.MoveFirst
            Do While rsUser.EOF = False
                mUserComp = mUserComp + "'" + rsUser!Code + "',"
                rsUser.MoveNext
            Loop
        End If
        rsUser.Close
        If mUserComp = "" Then Exit Sub
        mUserComp = Mid(mUserComp, 1, Len(mUserComp) - 1)
    End If
    
    GridComp.Clear
    Dim mCompany As String, Rootitem As Node, mSno As Integer, mRoot As Integer
    Dim mStr As String
    mRoot = 0
    
    mRoot = mRoot + 1
    If InStr(mCompany, "#") <> 0 Then mCompany = Mid(mCompany, 2)
    Dim rsComp As New ADODB.Recordset
    rsComp.CursorLocation = adUseClient
    If UCase(gUser) <> "SUPER" Then
        If InStr(UCase(mUserComp), "ALL") <> 0 Then
            rsComp.Open "Select Code,Name from " + gDataBaseGenStr + "TfatComp " + IIf(mUserComp <> "", " Where Code in (" + mUserComp + ")", "") + " order by Code", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rsComp.Open "Select Code,Name from " + gDataBaseGenStr + "TfatComp " + IIf(mUserComp <> "", " Where Code in (" + mUserComp + ")", "") + " order by Code", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    Else
        rsComp.Open "Select Code,Name from " + gDataBaseGenStr + "TfatComp order by Code", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    End If
    GridComp.Rows = 2
    GridComp.TextMatrix(0, 1) = "CODE "
    GridComp.TextMatrix(0, 2) = "COMPANY NAME "
    GridComp.TextMatrix(0, 3) = "LOGO "
    If rsComp.EOF = False Then
        rsComp.MoveFirst
        mStr = rsComp.Fields("Name")
        Dim i As Integer
        i = 1
        'With TreeViewCompany.Nodes
            Do Until rsComp.EOF
                   'Set Rootitem = .Add("root" + Trim(Str(mRoot)), tvwChild, , rsComp.Fields("name"), 2)
                   GridComp.TextMatrix(i, 1) = rsComp.Fields("Code")
                   GridComp.TextMatrix(i, 2) = rsComp.Fields("Name")
                   i = i + 1
                   GridComp.Rows = GridComp.Rows + 1
                rsComp.MoveNext
            Loop
        'End With
    End If
    rsComp.Close
    If GridComp.Rows <> 2 Then GridComp.Rows = GridComp.Rows - 1
    GridComp.SetFocus
End Sub

Private Sub XButton1_Click()
    Unload Me
End Sub
Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        'Debug.Print CStr(xdatabase.Fields(i).Type) + "  " + xdatabase.Fields(i).Name
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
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
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = Format(Now, "YYYYMMDDHHMM")
    Next
End Function


Public Function FormSetup(mForm As Form, Optional mNotChangeForm As Boolean = True, Optional mWidthChange As Boolean = True, Optional mChangeHeightWidth As Boolean = False)
    Dim mHeight As Integer, mWidth As Integer, mFrame As Boolean
    mHeight = FrmMain.Height - 570
    mWidth = FrmMain.Width
    
    Dim mDiff As Integer
    
    If mNotChangeForm <> False Then
        With mForm
            If .Height < mHeight Then
                .Height = mHeight - 100
                'If mWidthChange = True Then .Width = mWidth - 750
                Dim NewControl As Variant
                
                For Each NewControl In mForm.Controls
                    If TypeOf NewControl Is Frame Then
                        If UCase(NewControl.Name) = "FRAMEFOOTER" Then
                            NewControl.Top = .Height - NewControl.Height - 200
                            mFrame = True
                        End If
                    End If
                Next
                
                For Each NewControl In mForm.Controls
                    If TypeOf NewControl Is MSHFlexGrid Then
                        If UCase(NewControl.Name) = "GRID" Then
                            If mFrame = True Then
                                NewControl.Height = .FrameFooter.Top - .Grid.Top - 200
                            End If
                        End If
                    End If
                Next
            End If
        End With
    End If
    
    mForm.Top = 570 + ((mHeight - mForm.Height) / 2)
    mForm.Left = ((mWidth) / 2)
End Function


Public Function DatabaseCollect()
Dim mDataBase As String, Cnndatabase As New ADODB.Connection
    Dim mSqlServer As String, mPWD As String
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mDataBase = mD
        mSqlServer = rsmain.Fields("servername")
        'gNature001 = mD
        'mPWD = rsmain.Fields("Password")
    End If
    rsmain.Close
    Cnndatabase.Close
    Dim mconnstr As String
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + mSqlServer + ";Initial Catalog=" + mD + ";Password = " + IIf(Trim(mPWD) <> "", " '" + mPWD + "'", "") + ";"
    'Xmain.gsDbDbf.ConnectionString = mconnstr
    Cnndatabase.ConnectionString = mconnstr
    Cnndatabase.Open
    


End Function
