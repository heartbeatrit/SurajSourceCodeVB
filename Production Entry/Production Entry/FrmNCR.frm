VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmNCR 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8445
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13905
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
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
   ScaleHeight     =   8445
   ScaleWidth      =   13905
   Begin SSLProd.printdoc printdoc 
      Height          =   3735
      Left            =   4080
      TabIndex        =   100
      Top             =   720
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   6588
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   495
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   14415
      Begin XButtons.XButton cmdexit 
         Height          =   405
         Left            =   13380
         TabIndex        =   24
         Top             =   45
         Width           =   390
         _ExtentX        =   688
         _ExtentY        =   714
         ForeColor       =   0
         ImageLeft       =   3
         Picture         =   "FrmNCR.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   134094
      End
      Begin VB.Label LblMode 
         BackStyle       =   0  'Transparent
         Caption         =   "."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   11040
         TabIndex        =   103
         Top             =   120
         Width           =   7215
      End
      Begin VB.Label lblheading 
         BackStyle       =   0  'Transparent
         Caption         =   "NCR Entry"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   240
         TabIndex        =   25
         Top             =   105
         Width           =   7215
      End
   End
   Begin VB.Frame framefooter 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   0
      TabIndex        =   18
      Top             =   7800
      Width           =   14025
      Begin VB.PictureBox Picture5 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   615
         Left            =   0
         ScaleHeight     =   585
         ScaleWidth      =   6465
         TabIndex        =   98
         Top             =   0
         Visible         =   0   'False
         Width           =   6495
         Begin VB.OptionButton OptRec 
            BackColor       =   &H8000000B&
            Caption         =   "RECEIVER COPY"
            Height          =   240
            Left            =   2880
            TabIndex        =   99
            Top             =   120
            Visible         =   0   'False
            Width           =   1815
         End
      End
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   10440
         TabIndex        =   20
         Top             =   45
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "FrmNCR.frx":055A
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   134092
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12765
         TabIndex        =   21
         Top             =   45
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmNCR.frx":0AB4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   134092
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   11640
         TabIndex        =   19
         Top             =   45
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmNCR.frx":100E
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   134092
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   11640
         TabIndex        =   22
         Top             =   15
         Visible         =   0   'False
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "FrmNCR.frx":1568
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   134092
      End
      Begin VB.Line Line1 
         X1              =   -240
         X2              =   13920
         Y1              =   0
         Y2              =   0
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   7095
      Left            =   120
      TabIndex        =   26
      Top             =   600
      Width           =   13695
      _ExtentX        =   24156
      _ExtentY        =   12515
      _Version        =   393216
      Tabs            =   4
      Tab             =   3
      TabsPerRow      =   4
      TabHeight       =   520
      BackColor       =   -2147483637
      ForeColor       =   192
      TabCaption(0)   =   "MAIN INFORMATION"
      TabPicture(0)   =   "FrmNCR.frx":1AC2
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Picture4"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "PRODUCT COMPLAINT"
      TabPicture(1)   =   "FrmNCR.frx":1ADE
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "TxtPcs"
      Tab(1).Control(1)=   "txtLot"
      Tab(1).Control(2)=   "GridComplain"
      Tab(1).Control(3)=   "Label8"
      Tab(1).ControlCount=   4
      TabCaption(2)   =   "ACTION TAKEN"
      TabPicture(2)   =   "FrmNCR.frx":1AFA
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Picture2"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "PREVENTIVE ACTION"
      TabPicture(3)   =   "FrmNCR.frx":1B16
      Tab(3).ControlEnabled=   -1  'True
      Tab(3).Control(0)=   "Picture3"
      Tab(3).Control(0).Enabled=   0   'False
      Tab(3).ControlCount=   1
      Begin VB.TextBox TxtPcs 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -72840
         MaxLength       =   50
         TabIndex        =   96
         Text            =   "Text1"
         Top             =   480
         Width           =   2055
      End
      Begin VB.TextBox txtLot 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   -73800
         TabIndex        =   95
         Top             =   1080
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   6615
         Left            =   -74880
         ScaleHeight     =   6585
         ScaleWidth      =   13425
         TabIndex        =   60
         Top             =   360
         Width           =   13455
         Begin VB.TextBox txtRoot 
            Appearance      =   0  'Flat
            Height          =   855
            Left            =   2280
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   68
            Text            =   "FrmNCR.frx":1B32
            Top             =   240
            Width           =   10935
         End
         Begin VB.TextBox txtCrAction1 
            Appearance      =   0  'Flat
            Height          =   615
            Left            =   2280
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   67
            Text            =   "FrmNCR.frx":1B38
            Top             =   1200
            Width           =   8295
         End
         Begin VB.TextBox txtCrAction2 
            Appearance      =   0  'Flat
            Height          =   615
            Left            =   2280
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   66
            Text            =   "FrmNCR.frx":1B3E
            Top             =   1920
            Width           =   8295
         End
         Begin VB.TextBox txtCrAction3 
            Appearance      =   0  'Flat
            Height          =   615
            Left            =   2280
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   65
            Text            =   "FrmNCR.frx":1B44
            Top             =   2640
            Width           =   8295
         End
         Begin VB.TextBox txtCCAction1 
            Appearance      =   0  'Flat
            Height          =   615
            Left            =   2280
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   64
            Text            =   "FrmNCR.frx":1B4A
            Top             =   3360
            Width           =   8295
         End
         Begin VB.TextBox txtCCAction2 
            Appearance      =   0  'Flat
            Height          =   615
            Left            =   2280
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   63
            Text            =   "FrmNCR.frx":1B50
            Top             =   4080
            Width           =   8295
         End
         Begin VB.TextBox txtCCAction3 
            Appearance      =   0  'Flat
            Height          =   615
            Left            =   2280
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   62
            Text            =   "FrmNCR.frx":1B56
            Top             =   4800
            Width           =   8295
         End
         Begin VB.TextBox txtPAction 
            Appearance      =   0  'Flat
            Height          =   855
            Left            =   2280
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   61
            Text            =   "FrmNCR.frx":1B5C
            Top             =   5520
            Width           =   8295
         End
         Begin MSComCtl2.DTPicker txtCrDate1 
            Height          =   375
            Left            =   11280
            TabIndex        =   69
            Top             =   1200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   183762945
            CurrentDate     =   40642
         End
         Begin MSComCtl2.DTPicker txtCrDate2 
            Height          =   375
            Left            =   11280
            TabIndex        =   70
            Top             =   1920
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   183762945
            CurrentDate     =   40642
         End
         Begin MSComCtl2.DTPicker txtCrDate3 
            Height          =   375
            Left            =   11280
            TabIndex        =   71
            Top             =   2640
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   183762945
            CurrentDate     =   40642
         End
         Begin MSComCtl2.DTPicker txtCCDate1 
            Height          =   375
            Left            =   11280
            TabIndex        =   72
            Top             =   3360
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   183762945
            CurrentDate     =   40642
         End
         Begin MSComCtl2.DTPicker txtCCDate2 
            Height          =   375
            Left            =   11280
            TabIndex        =   73
            Top             =   4080
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   183762945
            CurrentDate     =   40642
         End
         Begin MSComCtl2.DTPicker txtCCDate3 
            Height          =   375
            Left            =   11280
            TabIndex        =   74
            Top             =   4800
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   183762945
            CurrentDate     =   40642
         End
         Begin MSComCtl2.DTPicker txtPActionDate 
            Height          =   375
            Left            =   11280
            TabIndex        =   75
            Top             =   5520
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   183762945
            CurrentDate     =   40642
         End
         Begin VB.Label Label17 
            BackStyle       =   0  'Transparent
            Caption         =   "Root Cause"
            Height          =   255
            Left            =   120
            TabIndex        =   92
            Top             =   240
            Width           =   1575
         End
         Begin VB.Label Label21 
            BackStyle       =   0  'Transparent
            Caption         =   "Corrective Action"
            Height          =   255
            Left            =   120
            TabIndex        =   91
            Top             =   1200
            Width           =   1575
         End
         Begin VB.Label Label22 
            BackStyle       =   0  'Transparent
            Caption         =   "1."
            Height          =   255
            Left            =   1800
            TabIndex        =   90
            Top             =   1200
            Width           =   135
         End
         Begin VB.Label Label23 
            BackStyle       =   0  'Transparent
            Caption         =   "2."
            Height          =   255
            Left            =   1800
            TabIndex        =   89
            Top             =   1920
            Width           =   135
         End
         Begin VB.Label Label24 
            BackStyle       =   0  'Transparent
            Caption         =   "3."
            Height          =   255
            Left            =   1800
            TabIndex        =   88
            Top             =   2640
            Width           =   135
         End
         Begin VB.Label Label26 
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   255
            Left            =   10680
            TabIndex        =   87
            Top             =   1200
            Width           =   2055
         End
         Begin VB.Label Label27 
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   255
            Left            =   10680
            TabIndex        =   86
            Top             =   1920
            Width           =   2055
         End
         Begin VB.Label Label28 
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   255
            Left            =   10680
            TabIndex        =   85
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label29 
            BackStyle       =   0  'Transparent
            Caption         =   "Checking  of  Corrective Action"
            Height          =   855
            Left            =   120
            TabIndex        =   84
            Top             =   3360
            Width           =   1575
         End
         Begin VB.Label Label30 
            BackStyle       =   0  'Transparent
            Caption         =   "1."
            Height          =   255
            Left            =   1800
            TabIndex        =   83
            Top             =   3360
            Width           =   135
         End
         Begin VB.Label Label31 
            BackStyle       =   0  'Transparent
            Caption         =   "2."
            Height          =   255
            Left            =   1800
            TabIndex        =   82
            Top             =   4080
            Width           =   135
         End
         Begin VB.Label Label32 
            BackStyle       =   0  'Transparent
            Caption         =   "3."
            Height          =   255
            Left            =   1800
            TabIndex        =   81
            Top             =   4800
            Width           =   135
         End
         Begin VB.Label Label33 
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   255
            Left            =   10680
            TabIndex        =   80
            Top             =   3360
            Width           =   2055
         End
         Begin VB.Label Label34 
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   255
            Left            =   10680
            TabIndex        =   79
            Top             =   4080
            Width           =   2055
         End
         Begin VB.Label Label35 
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   255
            Left            =   10680
            TabIndex        =   78
            Top             =   4800
            Width           =   2055
         End
         Begin VB.Label Label50 
            BackStyle       =   0  'Transparent
            Caption         =   "Preventive Action"
            Height          =   255
            Left            =   120
            TabIndex        =   77
            Top             =   5520
            Width           =   1575
         End
         Begin VB.Label Label45 
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   255
            Left            =   10680
            TabIndex        =   76
            Top             =   5520
            Width           =   2055
         End
      End
      Begin VB.PictureBox Picture3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   6615
         Left            =   120
         ScaleHeight     =   6585
         ScaleWidth      =   13425
         TabIndex        =   49
         Top             =   360
         Width           =   13455
         Begin VB.TextBox txtVDecision 
            Appearance      =   0  'Flat
            Height          =   975
            Left            =   2280
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   52
            Text            =   "FrmNCR.frx":1B62
            Top             =   1440
            Width           =   8175
         End
         Begin VB.TextBox txtFinalDecision 
            Appearance      =   0  'Flat
            Height          =   975
            Left            =   2280
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   51
            Text            =   "FrmNCR.frx":1B68
            Top             =   240
            Width           =   8175
         End
         Begin VB.ComboBox CmbVerifyBy 
            Height          =   360
            Left            =   2280
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   50
            Top             =   2640
            Width           =   4695
         End
         Begin MSComCtl2.DTPicker txtFinalDecisionDate 
            Height          =   375
            Left            =   11280
            TabIndex        =   53
            Top             =   240
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   183762945
            CurrentDate     =   40642
         End
         Begin MSComCtl2.DTPicker txtVDecisionDate 
            Height          =   375
            Left            =   11280
            TabIndex        =   54
            Top             =   1440
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   183762945
            CurrentDate     =   40642
         End
         Begin VB.Label Label40 
            BackStyle       =   0  'Transparent
            Caption         =   "Verification By"
            Height          =   255
            Left            =   120
            TabIndex        =   59
            Top             =   2640
            Width           =   1815
         End
         Begin VB.Label Label42 
            BackStyle       =   0  'Transparent
            Caption         =   "Verification of Decision"
            Height          =   855
            Left            =   120
            TabIndex        =   58
            Top             =   1440
            Width           =   1575
         End
         Begin VB.Label Label43 
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   255
            Left            =   10680
            TabIndex        =   57
            Top             =   1440
            Width           =   2055
         End
         Begin VB.Label Label44 
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   255
            Left            =   10680
            TabIndex        =   56
            Top             =   240
            Width           =   2055
         End
         Begin VB.Label Label49 
            BackStyle       =   0  'Transparent
            Caption         =   "Final Decision"
            Height          =   255
            Left            =   120
            TabIndex        =   55
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.PictureBox Picture4 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   6615
         Left            =   -74880
         ScaleHeight     =   6585
         ScaleWidth      =   13425
         TabIndex        =   27
         Top             =   420
         Width           =   13455
         Begin VB.TextBox TxtSubType 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   8520
            MaxLength       =   50
            TabIndex        =   101
            Text            =   "Text1"
            Top             =   3600
            Width           =   1575
         End
         Begin VB.ComboBox CmbEmpSr 
            Height          =   360
            Left            =   8520
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   11
            Top             =   3120
            Width           =   4695
         End
         Begin VB.TextBox txtComplain 
            Appearance      =   0  'Flat
            Height          =   1815
            Left            =   2040
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   17
            Text            =   "FrmNCR.frx":1B6E
            Top             =   4560
            Width           =   11175
         End
         Begin VB.TextBox txtHeatNo 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   8520
            MaxLength       =   50
            TabIndex        =   16
            Text            =   "Text1"
            Top             =   4080
            Width           =   2655
         End
         Begin VB.TextBox txtLotNo 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   2040
            MaxLength       =   50
            TabIndex        =   15
            Text            =   "Text1"
            Top             =   4080
            Width           =   4695
         End
         Begin VB.ComboBox CmbType 
            Height          =   360
            ItemData        =   "FrmNCR.frx":1B74
            Left            =   5040
            List            =   "FrmNCR.frx":1B8D
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   3600
            Width           =   1695
         End
         Begin VB.TextBox txtGrade 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   11640
            MaxLength       =   50
            TabIndex        =   14
            Text            =   "Text1"
            Top             =   3600
            Width           =   1575
         End
         Begin VB.TextBox txtSize 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   2040
            MaxLength       =   50
            TabIndex        =   12
            Text            =   "Text1"
            Top             =   3600
            Width           =   2055
         End
         Begin VB.ComboBox CmbFromEmp 
            Enabled         =   0   'False
            Height          =   360
            Left            =   2040
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   9
            Top             =   2640
            Width           =   4695
         End
         Begin VB.ComboBox CmbToEmp 
            Height          =   360
            Left            =   8520
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   2640
            Width           =   4695
         End
         Begin VB.ComboBox CmbDivision 
            Height          =   360
            Left            =   8520
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   8
            Top             =   2160
            Width           =   4695
         End
         Begin VB.ComboBox CmbFromDept 
            Height          =   360
            Left            =   2040
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   2160
            Width           =   4695
         End
         Begin VB.ComboBox CmbLocation 
            Height          =   360
            Left            =   8520
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   1680
            Width           =   4695
         End
         Begin VB.ComboBox CmbToSection4 
            Height          =   360
            Left            =   2040
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   5
            Top             =   1680
            Width           =   4695
         End
         Begin VB.ComboBox CmbToSection3 
            Height          =   360
            Left            =   8520
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   1200
            Width           =   4695
         End
         Begin VB.ComboBox CmbToSection2 
            Height          =   360
            Left            =   2040
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   1200
            Width           =   4695
         End
         Begin VB.TextBox txtSrl 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   375
            Left            =   2040
            Locked          =   -1  'True
            TabIndex        =   30
            Text            =   "Text1"
            Top             =   120
            Width           =   1215
         End
         Begin VB.ComboBox CmbCompType 
            Height          =   360
            ItemData        =   "FrmNCR.frx":1BC7
            Left            =   8520
            List            =   "FrmNCR.frx":1BD4
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   0
            Top             =   120
            Width           =   4695
         End
         Begin VB.ComboBox CmbFromSection 
            Height          =   360
            Left            =   2040
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   720
            Width           =   4695
         End
         Begin VB.ComboBox CmbToSection 
            Height          =   360
            Left            =   8520
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   720
            Width           =   4695
         End
         Begin MSComCtl2.DTPicker TxtNCRDate 
            Height          =   375
            Left            =   5160
            TabIndex        =   31
            Top             =   120
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            Format          =   183762945
            CurrentDate     =   40642
         End
         Begin VB.Label Label16 
            BackStyle       =   0  'Transparent
            Caption         =   "SubType"
            Height          =   255
            Left            =   7080
            TabIndex        =   102
            Top             =   3600
            Width           =   1455
         End
         Begin VB.Label Label7 
            BackStyle       =   0  'Transparent
            Caption         =   "To Sr. Emp"
            Height          =   255
            Left            =   7080
            TabIndex        =   94
            Top             =   3120
            Width           =   1335
         End
         Begin VB.Label LblComplain 
            BackStyle       =   0  'Transparent
            Caption         =   "Nature of Complaint"
            Height          =   255
            Left            =   120
            TabIndex        =   48
            Top             =   4560
            Width           =   2175
         End
         Begin VB.Label Label11 
            BackStyle       =   0  'Transparent
            Caption         =   "Heat No."
            Height          =   255
            Left            =   7080
            TabIndex        =   47
            Top             =   4080
            Width           =   1455
         End
         Begin VB.Label Label2 
            BackStyle       =   0  'Transparent
            Caption         =   "Lot No."
            Height          =   255
            Left            =   120
            TabIndex        =   46
            Top             =   4080
            Width           =   1455
         End
         Begin VB.Label Label13 
            BackStyle       =   0  'Transparent
            Caption         =   "Grade"
            Height          =   255
            Left            =   10440
            TabIndex        =   45
            Top             =   3600
            Width           =   1455
         End
         Begin VB.Label Label12 
            BackStyle       =   0  'Transparent
            Caption         =   "Size"
            Height          =   255
            Left            =   120
            TabIndex        =   44
            Top             =   3600
            Width           =   1455
         End
         Begin VB.Label LblType 
            BackStyle       =   0  'Transparent
            Caption         =   "Type"
            Height          =   255
            Left            =   4440
            TabIndex        =   43
            Top             =   3600
            Width           =   495
         End
         Begin VB.Label Label10 
            BackStyle       =   0  'Transparent
            Caption         =   "From Emp"
            Height          =   255
            Left            =   120
            TabIndex        =   42
            Top             =   2640
            Width           =   1575
         End
         Begin VB.Label Label5 
            BackStyle       =   0  'Transparent
            Caption         =   "To Employee"
            Height          =   255
            Left            =   7080
            TabIndex        =   41
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label Label6 
            BackStyle       =   0  'Transparent
            Caption         =   "Division"
            Height          =   255
            Left            =   7080
            TabIndex        =   40
            Top             =   2160
            Width           =   1575
         End
         Begin VB.Label Label20 
            BackStyle       =   0  'Transparent
            Caption         =   "To Section 4"
            Height          =   255
            Left            =   120
            TabIndex        =   39
            Top             =   1680
            Width           =   1455
         End
         Begin VB.Label Label19 
            BackStyle       =   0  'Transparent
            Caption         =   "To Section 3"
            Height          =   255
            Left            =   7080
            TabIndex        =   38
            Top             =   1200
            Width           =   1455
         End
         Begin VB.Label Label18 
            BackStyle       =   0  'Transparent
            Caption         =   "To Section 2"
            Height          =   255
            Left            =   120
            TabIndex        =   37
            Top             =   1200
            Width           =   1455
         End
         Begin VB.Label Label25 
            BackStyle       =   0  'Transparent
            Caption         =   "Department"
            Height          =   255
            Left            =   120
            TabIndex        =   36
            Top             =   2160
            Width           =   1815
         End
         Begin VB.Label Label4 
            BackStyle       =   0  'Transparent
            Caption         =   "Location"
            Height          =   255
            Left            =   7080
            TabIndex        =   35
            Top             =   1680
            Width           =   1575
         End
         Begin VB.Label Label3 
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   255
            Left            =   4560
            TabIndex        =   34
            Top             =   120
            Width           =   2055
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "NCR No."
            Height          =   255
            Left            =   120
            TabIndex        =   33
            Top             =   120
            Width           =   2055
         End
         Begin VB.Label Label15 
            BackStyle       =   0  'Transparent
            Caption         =   "Type of Complaint"
            Height          =   495
            Left            =   7080
            TabIndex        =   32
            Top             =   120
            Width           =   1455
         End
         Begin VB.Label Label9 
            BackStyle       =   0  'Transparent
            Caption         =   "From Section"
            Height          =   255
            Left            =   120
            TabIndex        =   29
            Top             =   720
            Width           =   2055
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "To Section"
            Height          =   255
            Left            =   7080
            TabIndex        =   28
            Top             =   720
            Width           =   1455
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridComplain 
         Height          =   5895
         Left            =   -74880
         TabIndex        =   93
         Top             =   960
         Width           =   13335
         _ExtentX        =   23521
         _ExtentY        =   10398
         _Version        =   393216
         Rows            =   39
         Cols            =   3
         RowHeightMin    =   400
         BackColorBkg    =   16777215
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   "Sr. No. |                         Nature of Complaints  | Nos of Pcs"
         _NumberOfBands  =   1
         _Band(0).Cols   =   3
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Number of Pcs"
         Height          =   255
         Left            =   -74760
         TabIndex        =   97
         Top             =   480
         Width           =   1455
      End
   End
End
Attribute VB_Name = "FrmNCR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mEntrymode As String, mYearCode As String, mtype As String
    Public mprefix As String, msrl As String, mSno As String, msubtype As String
    Dim mRowSel As Integer
    Dim mColSel As Integer
        
    'Printing
    Dim mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign1 As New ADODB.Recordset, rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency, mtable As String
    Dim mTableStk As String, mBatch As String, mFinalStore As String
    Dim mQtyLock As Boolean, mInkType As Boolean
    Dim mAutoTransfer As Boolean
    Public mToStore As String
    
Private Sub CmbCompType_Click()
If CmbCompType.text = "PRODUCT" Then
        SSTab1.TabEnabled(1) = True
        txtComplain.Visible = False
        LblComplain.Visible = False
        CmbEmpSr.Visible = False
        Label7.Visible = False
    Else
        Label7.Visible = True
        SSTab1.TabEnabled(1) = False
        txtComplain.Visible = True
        LblComplain.Visible = True
        CmbEmpSr.Visible = True
    End If
End Sub

Private Sub cmdcancel_Click()
   Unload Me
    frmNcrList.Show
End Sub

Private Sub cmdExit_Click()
    Unload Me
    frmNcrList.Show
   ' Unload frmmain
    Exit Sub
End Sub

Private Sub cmdNCR_Click()
    FrmNCRClear.Show vbModal
    If FrmNCRClear.Tag <> "" Then
        Unload Me
    Else
        Unload FrmNCRClear
    End If
End Sub

Private Sub cmdPrint_Click()
    printdoc.getdesigndata "SG"
    printdoc.Top = (Me.Height - printdoc.Height) / 2
    printdoc.Left = (Me.Width - printdoc.Width) / 2
    printdoc.Visible = True


'Dim mStr As String
'Dim mRs As New ADODB.Recordset
'Dim i As Integer
' If CmbCompType.text = "PRODUCT" Then
'    'For i = 0 To 1
'    mStr = " select NcrMain.*," _
'            & " Case When Row_number() Over(Order By NcrMain.Srl,NcrProduct.Sno)='1' Then 'NATURE OF COMPLAINT' Else '' End as Sno,Descr,Pcs From NCRMain Left Outer Join NCRProduct on NCRMain.branch = NCrProduct.Branch and NCRMain.YearCode=NCRProduct.YearCode and NCRMain.Type = NcrProduct.Type and NCRMain.Srl =NCrProduct.Srl " _
'           & " Where NCRMain.YearCode = '" + gYearcode + "' And NCRMain.Type = 'NCR' and NCRMain.NCRdate = '" + Format(TxtNCRDate.Value, "DD-MMM-YYYY") + "' and NCRMain.Srl = '" + txtSrl.text + "' and NCRProduct.Pcs<>0"
'       Set mRs = Nothing
'       mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
'       If mRs.EOF <> True Then
'
'           'If OptSr.Value = True Then
'                   Set NCRReportProd.DataSource = Nothing
'                   Set NCRReportProd.DataSource = mRs
'                   NCRReportProd.Sections("Section4").Controls("LblDate").Caption = Format(mRs.Fields("NCRDate"), "DD/MM/YYYY")
'                   NCRReportProd.Sections("Section2").Controls("LblSrl").Caption = mRs.Fields("Srl")
'                   NCRReportProd.Sections("Section2").Controls("LblFromDept").Caption = mRs.Fields("FromDept")
'                   'NCRReportProd.Sections("Section2").Controls("LblToDept").Caption = mRs.Fields("ToDept")
'                   NCRReportProd.Sections("Section2").Controls("LblFromEmp").Caption = mRs.Fields("FromEmp")
'                   NCRReportProd.Sections("Section2").Controls("LblToEmp").Caption = mRs.Fields("ToEmp")
'                   NCRReportProd.Sections("Section2").Controls("LblFromEmp").Caption = mRs.Fields("FromEmp")
'                   NCRReportProd.Sections("Section2").Controls("LblLocation").Caption = mRs.Fields("Location")
'                   NCRReportProd.Sections("Section2").Controls("LblDivision").Caption = mRs.Fields("Division")
'                   NCRReportProd.Sections("Section2").Controls("LblSize").Caption = mRs.Fields("Size")
'                   NCRReportProd.Sections("Section2").Controls("LblGrade").Caption = mRs.Fields("Grade")
'                   'NCRReportProd.Sections("Section2").Controls("LblType").Caption = mRs.Fields("pType")
'                   NCRReportProd.Sections("Section2").Controls("LblType").Caption = mRs.Fields("ProdType")
'                   NCRReportProd.Sections("Section2").Controls("LblCompType").Caption = mRs.Fields("CompType")
'                   NCRReportProd.Sections("Section2").Controls("LblHeatNo").Caption = mRs.Fields("HeatNo")
'                   NCRReportProd.Sections("Section2").Controls("LblLotNo").Caption = mRs.Fields("LotNo")
'                   'NCRReportProd.Sections("Section2").Controls("LblComplaint").Caption = mRs.Fields("Complaint")
'                   NCRReportProd.Sections("Section2").Controls("LblToSection").Caption = mRs.Fields("ToSection")
'                   NCRReportProd.Sections("Section2").Controls("LblToSection2").Caption = mRs.Fields("ToSection2")
'                   NCRReportProd.Sections("Section2").Controls("LblToSection3").Caption = mRs.Fields("ToSection3")
'                   NCRReportProd.Sections("Section2").Controls("LblToSection4").Caption = mRs.Fields("ToSection4")
'                   NCRReportProd.Sections("Section2").Controls("LblTotalPcs").Caption = mRs.Fields("TotalPcs")
'                   NCRReportProd.Sections("Section3").Controls("LblRootCause").Caption = mRs.Fields("RootCause")
'                   NCRReportProd.Sections("Section3").Controls("LblCorrectiveAction1").Caption = mRs.Fields("CorrectiveAction1")
'                   NCRReportProd.Sections("Section3").Controls("LblCorrectiveAction23").Caption = mRs.Fields("CorrectiveAction2") + " " + mRs.Fields("CorrectiveAction3")
'
'
'                   NCRReportProd.Sections("Section3").Controls("LblCheckingCAction1").Caption = mRs.Fields("CheckingCAction1")
'                   NCRReportProd.Sections("Section3").Controls("LblCheckingCAction23").Caption = mRs.Fields("CheckingCAction2") + " " + mRs.Fields("CheckingCAction3")
'                   NCRReportProd.Sections("Section3").Controls("LblPreventAction").Caption = mRs.Fields("PreventAction")
'                   NCRReportProd.Sections("Section3").Controls("LblFinalDecision").Caption = mRs.Fields("FinalDecision")
'                   NCRReportProd.Sections("Section3").Controls("LblVerification").Caption = mRs.Fields("Verification")
'
'
'                   NCRReportProd.TopMargin = 1
'                   NCRReportProd.RightMargin = 1
'                   NCRReportProd.LeftMargin = 1
'                   NCRReportProd.BottomMargin = 2
'
'                   Dim x As Integer
'                   For x = 1 To 10000
'                   Next
'                   NCRReportProd.Show
'                   'NCRReportProd.PrintReport True, rptRangeAllPages, 1, 2
'       End If
'     '  Next
' Else
'    'If OptRec.Value = True Then
'    mStr = " select * From NCRMain " _
'           & " Where YearCode = '" + gYearcode + "' And Type = 'NCR' and NCRdate = '" + Format(TxtNCRDate.Value, "DD-MMM-YYYY") + "' and Srl = '" + txtSrl.text + "'"
'       mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
'       If mRs.EOF <> True Then
'
'           If OptRec.Value = True Then
'                   Set NCRReport.DataSource = Nothing
'                   Set NCRReport.DataSource = mRs
'                   NCRReport.Sections("Section4").Controls("LblDate").Caption = Format(mRs.Fields("NCRDate"), "DD/MM/YYYY")
'                   NCRReport.Sections("Section2").Controls("LblSrl").Caption = mRs.Fields("Srl")
'                   NCRReport.Sections("Section2").Controls("LblFromDept").Caption = mRs.Fields("FromDept")
'              '     NCRReport.Sections("Section2").Controls("LblToDept").Caption = mRs.Fields("ToDept")
'                   NCRReport.Sections("Section2").Controls("LblFromEmp").Caption = mRs.Fields("FromEmp")
'                   NCRReport.Sections("Section2").Controls("LblToEmp").Caption = mRs.Fields("ToEmp")
'                   NCRReport.Sections("Section2").Controls("LblFromEmp").Caption = mRs.Fields("FromEmp")
'                   NCRReport.Sections("Section2").Controls("LblLocation").Caption = mRs.Fields("Location")
'                   NCRReport.Sections("Section2").Controls("LblDivision").Caption = mRs.Fields("Division")
'                   NCRReport.Sections("Section2").Controls("LblSize").Caption = mRs.Fields("Size")
'                   NCRReport.Sections("Section2").Controls("LblGrade").Caption = mRs.Fields("Grade")
'                   NCRReport.Sections("Section2").Controls("LblType").Caption = mRs.Fields("pType")
'                   NCRReport.Sections("Section2").Controls("LblHeatNo").Caption = mRs.Fields("HeatNo")
'                   NCRReport.Sections("Section2").Controls("LblLotNo").Caption = mRs.Fields("LotNo")
'                   NCRReport.Sections("Section2").Controls("LblComplaint").Caption = mRs.Fields("Complaint")
'                   NCRReport.Sections("Section2").Controls("LblType").Caption = mRs.Fields("ProdType")
'                   NCRReport.Sections("Section2").Controls("LblCompType").Caption = mRs.Fields("CompType")
'                   NCRReport.Sections("Section2").Controls("LblToSection").Caption = mRs.Fields("ToSection")
'                   NCRReport.Sections("Section2").Controls("LblToSection2").Caption = mRs.Fields("ToSection2")
'                   NCRReport.Sections("Section2").Controls("LblToSection3").Caption = mRs.Fields("ToSection3")
'                   NCRReport.Sections("Section2").Controls("LblToSection4").Caption = mRs.Fields("ToSection4")
'
'                          ' Dim i As Integer
'                           For i = 1 To 10000
'                           Next
'                  'Printer.PaperSize = vbPRPSA4
'
'                   NCRReport.TopMargin = 1
'                   NCRReport.RightMargin = 0.25
'                   NCRReport.LeftMargin = 0.25
'                   NCRReport.BottomMargin = 2
'
'                   NCRReport.Show
'       Else
'                   Set NCRReportMain.DataSource = Nothing
'                   Set NCRReportMain.DataSource = mRs
'                   NCRReportMain.Sections("Section4").Controls("LblDate").Caption = Format(mRs.Fields("NCRDate"), "DD/MM/YYYY")
'                   NCRReportMain.Sections("Section4").Controls("Label3").Caption = "RECEIVER COPY"
'                   NCRReportMain.Sections("Section2").Controls("LblSrl").Caption = mRs.Fields("Srl")
'                   NCRReportMain.Sections("Section2").Controls("LblFromDept").Caption = mRs.Fields("FromDept")
'                 '  NCRReportMain.Sections("Section2").Controls("LblToDept").Caption = mRs.Fields("ToDept")
'                   NCRReportMain.Sections("Section2").Controls("LblFromEmp").Caption = mRs.Fields("FromEmp")
'                   NCRReportMain.Sections("Section2").Controls("LblToEmp").Caption = mRs.Fields("ToEmp")
'                   NCRReportMain.Sections("Section2").Controls("LblFromEmp").Caption = mRs.Fields("FromEmp")
'                   NCRReportMain.Sections("Section2").Controls("LblLocation").Caption = mRs.Fields("Location")
'                   NCRReportMain.Sections("Section2").Controls("LblDivision").Caption = mRs.Fields("Division")
'                   NCRReportMain.Sections("Section2").Controls("LblSize").Caption = mRs.Fields("Size")
'                   NCRReportMain.Sections("Section2").Controls("LblGrade").Caption = mRs.Fields("Grade")
'                   NCRReportMain.Sections("Section2").Controls("LblType").Caption = mRs.Fields("pType")
'                   NCRReportMain.Sections("Section2").Controls("LblHeatNo").Caption = mRs.Fields("HeatNo")
'                   NCRReportMain.Sections("Section2").Controls("LblLotNo").Caption = mRs.Fields("LotNo")
'                   NCRReportMain.Sections("Section2").Controls("LblType").Caption = mRs.Fields("ProdType")
'                   NCRReportMain.Sections("Section2").Controls("LblCompType").Caption = mRs.Fields("CompType")
'                   NCRReportMain.Sections("Section2").Controls("LblToSection").Caption = mRs.Fields("ToSection")
'                   NCRReportMain.Sections("Section2").Controls("LblToSection2").Caption = mRs.Fields("ToSection2")
'                   NCRReportMain.Sections("Section2").Controls("LblToSection3").Caption = mRs.Fields("ToSection3")
'                   NCRReportMain.Sections("Section2").Controls("LblToSection4").Caption = mRs.Fields("ToSection4")
'
'                   NCRReportMain.Sections("Section2").Controls("LblComplaint").Caption = mRs.Fields("Complaint")
'                   NCRReportMain.Sections("Section2").Controls("LblRootCause").Caption = mRs.Fields("RootCause")
'                   NCRReportMain.Sections("Section2").Controls("LblCorrectiveAction1").Caption = mRs.Fields("CorrectiveAction1")
'                   NCRReportMain.Sections("Section2").Controls("LblCorrectiveAction23").Caption = mRs.Fields("CorrectiveAction2") + " " + mRs.Fields("CorrectiveAction3")
'
'
'                   NCRReportMain.Sections("Section2").Controls("LblCheckingCAction1").Caption = mRs.Fields("CheckingCAction1")
'                   NCRReportMain.Sections("Section2").Controls("LblCheckingCAction23").Caption = mRs.Fields("CheckingCAction2") + " " + mRs.Fields("CheckingCAction3")
'                   NCRReportMain.Sections("Section2").Controls("LblPreventAction").Caption = mRs.Fields("PreventAction")
'                   NCRReportMain.Sections("Section2").Controls("LblFinalDecision").Caption = mRs.Fields("FinalDecision")
'                   NCRReportMain.Sections("Section2").Controls("LblVerification").Caption = mRs.Fields("Verification")
'                   For i = 1 To 10000
'                   Next
'
'                   NCRReportMain.TopMargin = 1
'                   NCRReportMain.RightMargin = 0.25
'                   NCRReportMain.LeftMargin = 0.25
'                   NCRReportMain.BottomMargin = 2
'
'                           NCRReportMain.Show
'       End If
'
'
'       End If
'End If
'
End Sub

Private Sub cmdsave_Click()
'    Dim mStore As String, mstr As String
'   ' mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbStore.text + "'")
'
'
'    If msubtype = "MP" Then
'        mstr = "Select IsNull(WONumber,'') From Stock " _
'            & " Where Batch='" + txtF013.text + "' And Branch='" + gBranch + "' And Store='" + mStore + "'" _
'            & " And YearCode='" + mYearCode + "' And Type='" + mtype + "' And Prefix='" + mprefix + "' And Srl='" + msrl + "' And Sno='" + mSno + "'"
'    End If
'
'
'    If FindValue(mstr) <> txtF006.Tag Then
'        MsgBox "Work Order Not Found", vbOKOnly + vbInformation
'        Exit Sub
'    End If
'
    mYearCode = GetYearCode(TxtNCRDate.Value)
    gYearcode = mYearCode
  If CmbFromDept.text = "" Then
            MsgBox "From Department Not Selected", vbOKOnly + vbInformation
            Exit Sub
  End If
  If CmbFromEmp.text = "" Then
            MsgBox "From Employee not selected", vbOKOnly + vbInformation
            Exit Sub
  End If
  If CmbToEmp.text = "" Then
            MsgBox "To Employee not selected", vbOKOnly + vbInformation
            Exit Sub
  End If
  If CmbLocation.text = "" Then
            MsgBox "Location not selected", vbOKOnly + vbInformation
            Exit Sub
  End If
  If CmbDivision.text = "" Then
            MsgBox "Division not selected", vbOKOnly + vbInformation
            Exit Sub
  End If
If CmbCompType.text = "PRODUCT" Then
  
    If txtSize.text = "" Then
              MsgBox "Size not entered", vbOKOnly + vbInformation
              Exit Sub
    End If
    If TxtLotNo.text = "" Then
              MsgBox "Lot number not entered", vbOKOnly + vbInformation
              Exit Sub
    End If
    If txtHeatNo.text = "" Then
              MsgBox "Heat number not entered", vbOKOnly + vbInformation
              Exit Sub
    End If
End If
  If CmbCompType.text <> "PRODUCT" Then
    If txtComplain.text = "" Then
              MsgBox "Complain not entered", vbOKOnly + vbInformation
              Exit Sub
    End If
  End If
    If mEntrymode = "Add" Then
        txtsrl.text = FindDocno("select isnull(max(srl),'') as srl from NCRMain where branch = '" + gBranch + "' and yearcode='" + gYearcode + "' and type='NCR'")
        txtsrl.Enabled = False
        'txtsrl.text = GetSnoIncrease(txtsrl.text, 6)
        
        If FindValue("Select isnull(Srl,'') from NCRMain Where Branch='" + gBranch + "' And YearCode='" + gYearcode + "' and Type='NCR' and srl = '" + txtsrl.text + "'") <> "" Then
            txtsrl.text = GetSnoIncrease(txtsrl.text, 6)
        End If
    End If
'
    mtype = "NCR"
    CnnDatabase.BeginTrans

    Dim rsData As New ADODB.Recordset, i As Integer
    'gBranch = "HO"
    If mEntrymode <> "Add" Then
        CnnDatabase.Execute " Delete From NCRMain Where Branch='" + gBranch + "' And  YearCode='" + gYearcode + "' and Type='NCR' and Srl='" + txtsrl.text + "'"
        CnnDatabase.Execute " Delete From NCRProduct Where Branch='" + gBranch + "' And  YearCode='" + gYearcode + "' and Type='NCR' and Srl='" + txtsrl.text + "'"
    End If
    OpenRsAdd rsData, "NCRMain", ""
    With rsData
        .AddNew
        NullValueChange rsData
        !YearCode = gYearcode
        !Branch = gBranch
        !Type = mtype
        !srl = txtsrl.text
        !Ncrdate = Format(TxtNCRDate.Value, "DD-MMM-YYYY")
        !FromDept = CmbFromDept.text
        !ToDept = ""
        !Location = CmbLocation.text
        !Division = CmbDivision.text
        !FromEmp = CmbFromEmp.text
        !ToEmp = CmbToEmp.text
        !TotalPcs = Val(TxtPcs.text)
        !SubType = TxtSubType.text
        !Size = txtSize.text
        !pType = ""
        !Grade = txtGrade.text
        !LotNo = TxtLotNo.text
        !HeatNo = txtHeatNo.text
        !Complaint = txtComplain.text
        !RootCause = txtRoot.text
        !CheckingCAction1 = txtCCAction1.text
        !CheckingCAction2 = txtCCAction2.text
        !CheckingCAction3 = txtCCAction3.text
        !CheckingCDate1 = Format(txtCCDate1.Value, "DD-MMM-YYYY")
        !CheckingCDate2 = Format(txtCCDate2.Value, "DD-MMM-YYYY")
        !CheckingCDate3 = Format(txtCCDate3.Value, "DD-MMM-YYYY")
        !CorrectiveAction1 = txtCrAction1.text
        !CorrectiveAction2 = txtCrAction2.text
        !CorrectiveAction3 = txtCrAction3.text
        !CActionDate1 = Format(txtCrDate1.Value, "DD-MMM-YYYY")
        !CActionDate2 = Format(txtCrDate2.Value, "DD-MMM-YYYY")
        !CActionDate3 = Format(txtCrDate3.Value, "DD-MMM-YYYY")
        !PreventAction = txtPAction.text
        !PreventActionDate = Format(txtPActionDate.Value, "DD-MMM-YYYY")
        !FinalDecision = txtFinalDecision.text
        !FinalDecisionDate = Format(txtFinalDecisionDate.Value, "DD-MMM-YYYY")
        !Verification = txtVDecision.text
        !VerificationDate = Format(txtVDecisionDate.Value, "DD-MMM-YYYY")
        !VerificationBY = CmbVerifyBy.text
        !FromSection = CmbFromSection.text
        !ToSection = CmbToSection.text
        !SrEmp = CmbEmpSr.text
        !ProdType = CmbType.text
        !CompType = CmbCompType.text
        !ToSection2 = CmbToSection2.text
        !ToSection3 = CmbToSection3.text
        !ToSection4 = CmbToSection4.text
        
        .Update
    End With
    rsData.Close
    
    'Dim i As Integer
    For i = 1 To GridComplain.Rows - 1
    OpenRsAdd rsData, "NCRProduct", ""
    With rsData
        .AddNew
        NullValueChange rsData
        !YearCode = gYearcode
        !Branch = gBranch
        !Type = mtype
        !srl = txtsrl.text
        !Ncrdate = Format(TxtNCRDate.Value, "DD-MMM-YYYY")
        !Sno = GridComplain.TextMatrix(i, 0)
        !Descr = GridComplain.TextMatrix(i, 1)
        !Pcs = Val(GridComplain.TextMatrix(i, 2))
        .Update
    End With
    rsData.Close
    Next
    CnnDatabase.CommitTrans

    TextBoxBlank Me
   'frmNcrList.Show
'    txtF006.Tag = ""
'
'If mEntrymode <> "Add" Then
    Unload FrmNCR
    frmNcrList.Show
'End If
End Sub

Private Sub Form_Load()
'    gBranch = "SLCHND"
    CenterMe Me
    TxtNCRDate.Value = Now
    txtCrDate1.Value = Now
    txtCrDate2.Value = Now
    txtCrDate3.Value = Now
    txtPActionDate.Value = Now
    txtCCDate1.Value = Now
    txtCCDate2.Value = Now
    txtCCDate3.Value = Now
    If UCase(gUser) = "SUPER" Then CmbFromEmp.Enabled = True
    
    
   ' gUser = "002130"
    If FindValue("Select isnull(name,'') From sysobjects where name = 'NCRMain'") = "" Then
        Dim mStr As String
        mStr = "Create Table NCRMain (Branch varchar(6),YearCode varchar(11),Type varchar(3),Srl varchar(50),NCRDate DateTime,FromDept varchar(100),ToDept varchar(100),Location varchar(100),Division varchar(100),FromEmp varchar(100),ToEmp varchar(100),"
        mStr = mStr + "  Size varchar(100),pType varchar(50),Grade varchar(50),LotNo varchar(254),HeatNo varchar(100),Complaint Text,RootCause Text ,CorrectiveAction1 Text,CActionDate1 DateTime,CorrectiveAction2 Text,CActionDate2 DateTime,"
        mStr = mStr + " CorrectiveAction3 Text,CActionDate3 DateTime,CheckingCAction1 Text,CheckingCDate1 DateTime,CheckingCAction2 Text,CheckingCDate2 DateTime,CheckingCAction3 Text,CheckingCDate3 DateTime,"
        mStr = mStr + " PreventAction Text,PreventActionDate DateTime,FinalDecision Text,FinalDecisionDate DateTime,Verification TExt,VerificationDate DateTime,VerificationBy varchar(100)) "
        CnnDatabase.Execute mStr
    End If
    
    Dim rsFind As New ADODB.Recordset
    'Department
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dept From Dept Where branch='" + gBranch + "' Order By Dept", CnnDatabase, adOpenKeyset, adLockReadOnly
        CmbFromDept.Clear
       ' CmbToDept.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbFromDept.AddItem .Fields(0)
                'CmbToDept.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct EName+' ' + EFname+' ' + ESName,Empid From Employee Where branch='" + gBranch + "' and Status='w'  and empid<>'' Order By 1", CnnDatabase, adOpenKeyset, adLockReadOnly
        CmbFromEmp.Clear
        CmbToEmp.Clear
        CmbVerifyBy.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbFromEmp.AddItem .Fields(0)
                CmbToEmp.AddItem .Fields(0)
                CmbEmpSr.AddItem .Fields(0)
                If .Fields(1) = "000302" Then CmbVerifyBy.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Branch='" + gBranch + "' and Subtype='@E' And Fld ='F003' order by DFT", CnnDatabase, adOpenKeyset, adLockReadOnly
        CmbLocation.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbLocation.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    'F002 Division
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct F007 From Addonmas Where ISNULL(F007,'')<>'' order by F007", CnnDatabase, adOpenKeyset, adLockReadOnly
        CmbDivision.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbDivision.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select '' as Dft Union All Select Distinct Dft From Addons Where  Branch='" + gBranch + "' and Subtype='@E' And Fld ='F004' order by DFT", CnnDatabase, adOpenKeyset, adLockReadOnly
        CmbFromSection.Clear
        CmbToSection.Clear
        CmbToSection2.Clear
        CmbToSection3.Clear
        CmbToSection4.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbFromSection.AddItem .Fields(0)
                CmbToSection.AddItem .Fields(0)
                CmbToSection2.AddItem .Fields(0)
                CmbToSection3.AddItem .Fields(0)
                CmbToSection4.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    
    If UCase(FrmPWD.gUser) <> "SUPER" Then ComboDataSelect CmbFromEmp, FindValue("Select EName+' ' + EFname+' ' + ESName From Employee Where Empid ='" + FrmPWD.gUser + "'")
    If mEntrymode = "Add" Then
        TextBoxBlank Me
        LblMode.Caption = "Add Mode"
    End If
    If mEntrymode <> "Add" Then GetDataEdit
    If mEntrymode = "Add" Then
    
        SSTab1.TabEnabled(2) = False
        SSTab1.TabEnabled(3) = False
        Dim mlist As String
        mlist = ReadFile(App.Path + "\Complaint.txt", "")
        
        Dim mArr() As String, mToStore As String
        GridComplain.Rows = 2
        'TfatGTToStore.Inf wrte --> Type^000023~000024~100002%Type2^100020~100021~%
        Dim mComp As String
        If mlist <> "" Then
            'mToStore = Mid(mToStore, InStr(mToStore, mtype + "^") + 4)
            'mToStore = Mid(mToStore, 1, InStr(mToStore, "%") - 1)
            mArr = Split(mlist, "~")
            Dim i As Integer
            For i = 0 To UBound(mArr())
                GridComplain.TextMatrix(i + 1, 0) = i + 1
                GridComplain.TextMatrix(i + 1, 1) = mArr(i)
                GridComplain.Rows = GridComplain.Rows + 1
            Next
            GridComplain.Rows = GridComplain.Rows - 1
        End If
        
    End If
    If UCase(FrmPWD.gUser) = "SUPER" Then
        CmbFromEmp.Enabled = True
        CmbFromEmp.Locked = False
    End If
End Sub
Private Function GetDataEdit()
    Dim rsStock As New ADODB.Recordset
    rsStock.CursorLocation = adUseClient
    rsStock.Open "Select * from NCRMain where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and srl='" + msrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        LblMode.Caption = "Edit Mode"
        rsStock.MoveFirst
        txtsrl.text = msrl
        TxtNCRDate.Value = rsStock!Ncrdate
        TxtPcs.text = rsStock!TotalPcs
        ComboDataSelect CmbFromDept, rsStock!FromDept
        'ComboDataSelect CmbToDept, rsStock!ToDept
        ComboDataSelect CmbLocation, rsStock!Location
        ComboDataSelect CmbDivision, rsStock!Division
        ComboDataSelect CmbFromEmp, rsStock!FromEmp
        ComboDataSelect CmbToEmp, rsStock!ToEmp
        ComboDataSelect CmbFromSection, rsStock!FromSection
        ComboDataSelect CmbToSection, rsStock!ToSection
       ' txtSize.text = rsStock!Size
       txtSize.text = rsStock!Size
        TxtSubType.text = rsStock!SubType
        'txtType.text = rsStock!pType
        ComboDataSelect CmbEmpSr, rsStock!SrEmp
        ComboDataSelect CmbType, rsStock!ProdType
        ComboDataSelect CmbCompType, rsStock!CompType
        
        ComboDataSelect CmbToSection2, rsStock!ToSection2
        ComboDataSelect CmbToSection3, rsStock!ToSection3
        ComboDataSelect CmbToSection4, rsStock!ToSection4
       
        
        txtGrade.text = rsStock!Grade
        TxtLotNo.text = rsStock!LotNo
        txtHeatNo.text = rsStock!HeatNo
        txtComplain.text = rsStock!Complaint
        txtRoot.text = rsStock!RootCause
        txtCCAction1.text = rsStock!CheckingCAction1
        txtCCAction2.text = rsStock!CheckingCAction2
        txtCCAction3.text = rsStock!CheckingCAction3
        txtCCDate1.Value = rsStock!CheckingCDate1
        txtCCDate2.Value = rsStock!CheckingCDate2
        txtCCDate3.Value = rsStock!CheckingCDate3
        txtCrAction1.text = rsStock!CorrectiveAction1
        txtCrAction2.text = rsStock!CorrectiveAction2
        txtCrAction3.text = rsStock!CorrectiveAction3
        txtCrDate1.Value = rsStock!CActionDate1
        txtCrDate2.Value = rsStock!CActionDate2
        txtCrDate3.Value = rsStock!CActionDate3
        txtPAction.text = rsStock!PreventAction
        txtPActionDate.Value = rsStock!PreventActionDate
        txtFinalDecision.text = rsStock!FinalDecision
        txtFinalDecisionDate.Value = rsStock!FinalDecisionDate
        txtVDecision.text = rsStock!Verification
        txtVDecisionDate.Value = rsStock!VerificationDate
        ComboDataSelect CmbVerifyBy, rsStock!VerificationBY
    End If
    rsStock.Close
    
    
    GridComplain.Rows = 2
    Dim mRow As Integer
    mRow = 1
    rsStock.CursorLocation = adUseClient
    rsStock.Open "Select Sno,Descr,Pcs from NCRProduct where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and srl='" + msrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        Do While rsStock.EOF <> True
            GridComplain.TextMatrix(mRow, 0) = rsStock!Sno
            GridComplain.TextMatrix(mRow, 1) = rsStock!Descr
            GridComplain.TextMatrix(mRow, 2) = rsStock!Pcs
            mRow = mRow + 1
            GridComplain.Rows = GridComplain.Rows + 1
            rsStock.MoveNext
        Loop
    End If
    rsStock.Close
    GridComplain.Rows = GridComplain.Rows - 1
    Dim mName As String
    mName = FindValue("Select EName+' ' + EFname+' ' + ESName From Employee Where Empid = '" + FrmPWD.gUser + "'")
    If mName = CmbFromEmp.text Then
        Picture2.Enabled = False
        Picture3.Enabled = False
        
       ' Picture4.Enabled = False
        If txtCrAction1.text <> "" Then
            Picture4.Enabled = False
        End If
    ElseIf FrmPWD.gUser = "000302" Or UCase(FrmPWD.gUser) = "SUPER" Then
        Picture4.Enabled = False
        Picture2.Enabled = False
        GridComplain.Enabled = False
        TxtPcs.Enabled = False
        'Picture4.Enabled = True
        Picture3.Enabled = True
    ElseIf CmbFromEmp.text <> mName Then
        Picture4.Enabled = False
        Picture2.Enabled = True
        Picture3.Enabled = False
        GridComplain.Enabled = False
        TxtPcs.Enabled = False
      '  Picture4.Enabled = False
    End If
    
'    If gEntrymode = "Delete" Then
'        If gCompany = "PARIKH" Then
'            If FindValue("Select IsNull(IssueNo,'') from Stock where CharIndex('" + mYearCode + mtype + mprefix + "',IssueNo)<>0 And CharIndex('" + msrl + "',IssueNo)<>0") <> "" Then
'                cmdSave.Enabled = False
'            End If
'        End If
'        cmdSave.Caption = "Delete"
'        gridproduct.Enabled = False
'    End If
'
    If mEntrymode = "Print" Then
        cmdSave.Enabled = False
        LblMode.Caption = "Print Mode"
        'cmdSave.Visible = False
    End If
'    FrmAddon.GetDataEdit
End Function
    

Private Function PrintVoucher(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xdesignname As String)
    Dim msqlstr As String
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatformats where code='" + xdesignname + "'", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        '04483 05585 09783 09798 14982
        '1     7     13    19    25
        '  ColHeader
        '         BodyStart
        '               ChargesHeader
        '                     Footer
        '                           End.
        mBodyTop = Val(Mid(rsDocDesign.Fields("Dividers"), 7, 5))
        mBodyBottom = Val(Mid(rsDocDesign.Fields("Dividers"), 13, 5))
        mBase1 = "ordersstk"
        mTopMargin = 100
        mLeftMargin = 100
        mHeader = 0
        mColHeader = Val(Mid(rsDocDesign.Fields("Dividers"), 1, 5))
        mFooter = Val(Mid(rsDocDesign.Fields("Dividers"), 19, 5))
        mEnd = Val(Mid(rsDocDesign.Fields("Dividers"), 25, 5))
    End If
    rsDocDesign.Close
       
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from NCRMain " _
            & " Left Outer Join NCRProduct on ncrmain.Branch=ncrproduct.Branch and NCRMain.YearCode=Ncrproduct.YearCode " _
            & "   And ncrmain.Type=ncrproduct.type And " _
            & "   ncrmain.Srl=ncrproduct.Srl And NcrProduct.Pcs<>0 Where NcrMain.Branch='" + gBranch + "' and NCrmain.Yearcode='" + gYearcode + "' and ncrmain.Srl='" + txtsrl.text + "'"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
       msqlstr = " from NCRMain " _
            & " Left Outer Join NCRProduct on ncrmain.Branch=ncrproduct.Branch and NCRMain.YearCode=Ncrproduct.YearCode " _
            & "   And ncrmain.Type=ncrproduct.type And " _
            & "   ncrmain.Srl=ncrproduct.Srl And NcrProduct.Pcs<>0 Where NcrMain.Branch='" + gBranch + "' and NCrmain.Yearcode='" + gYearcode + "' and ncrmain.Srl='" + txtsrl.text + "'"
            Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    
    'Body Part Print
    Dim rsData As New ADODB.Recordset
    Dim rsdata1 As New ADODB.Recordset
    Dim mtop As Integer
    mbodylinetop = 0
    mtop = 0
    mxTop = 0
    mtopbody = 0
    rsData.CursorLocation = adUseClient
    If gCompany = "SURAJ" Then
        rsData.Open "select Distinct * from NcrProduct where Branch ='" + gBranch + "' and Yearcode='" + gYearcode + "' And Srl ='" + txtsrl.text + "' order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "select Distinct * from NcrProduct where Branch = '" + gBranch + "' and Yearcode='" + gYearcode + "' And Srl ='" + txtsrl.text + "' order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
                          msqlstr = " from NCRMain " _
            & " inner Join NCRProduct on ncrmain.Branch=ncrproduct.Branch and NCRMain.YearCode=Ncrproduct.YearCode  " _
            & "   And ncrmain.Type=ncrproduct.type And " _
            & "   ncrmain.Srl=ncrproduct.Srl And NcrProduct.Pcs<>0 Where NcrMain.Branch='" + gBranch + "' and NCrmain.Yearcode='" + gYearcode + "' and ncrmain.Srl='" + txtsrl.text + "' And sno ='" + rsData!Sno + "'"
 
         
            'If (mtop + mBodyTop) >= mBodyBottom Then
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                'rsDocDesign1.Close
                mtop = 0
                PageBreak xdesignname, xYearCode, xtype, xPrefix, xsrl
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                   msqlstr = " from NCRMain " _
            & " inner Join NCRProduct on ncrmain.Branch=ncrproduct.Branch and NCRMain.YearCode=Ncrproduct.YearCode " _
            & "   And ncrmain.Type=ncrproduct.type And " _
            & "   ncrmain.Srl=ncrproduct.Srl And NcrProduct.Pcs<>0 Where NcrMain.Branch='" + gBranch + "' and NCrmain.Yearcode='" + gYearcode + "' and ncrmain.Srl='" + txtsrl.text + "'  And sno ='" + rsData!Sno + "'"
         'transferintextfile msqlstr
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            Else
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            End If
            If blanktext = False Then mtop = mtop + mtopbody
            'Base1 Print
            rsData.MoveNext
            If mxTop <> 0 Then
                If mtop < mxTop Then
                    mtop = mxTop
                Else
                    mxTop = mtop
                End If
            End If
        Loop
        rsDocDesign.Close
    End If
    rsData.Close
    
    
    
    
    lastpage = True
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from NCRMain Where NcrMain.Branch='" + gBranch + "' and NCrmain.Yearcode='" + gYearcode + "' and ncrmain.Srl='" + txtsrl.text + "'"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

Private Sub GridComplain_DblClick()
    
    mRowSel = GridComplain.RowSel
    mColSel = GridComplain.ColSel
    If mColSel = 2 Then
        GridComplain.Row = mRowSel
        GridComplain.Col = mColSel
        txtLot.text = Val(GridComplain.TextMatrix(mRowSel, mColSel))
        txtLot.Top = GridComplain.Top + GridComplain.CellTop
        txtLot.Left = GridComplain.Left + GridComplain.CellLeft
        txtLot.Height = GridComplain.CellHeight
        txtLot.Width = GridComplain.CellWidth
        txtLot.Visible = True
        txtLot.SetFocus
    End If
End Sub

Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
   ' txtcopy.Visible = False
End Sub

Private Function PageBreak(xdesignname As String, xYearCode As String, xtype As String, xPrefix As String, xsrl As String)
    Dim msqlstr As String
    multiplepage = True
    lastpage = False
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from NCRMain " _
            & " Left Outer Join NCRProduct on ncrmain.Branch=ncrproduct.Branch and NCRMain.YearCode=Ncrproduct.YearCode " _
            & "   And ncrmain.Type=ncrproduct.type And " _
            & "   ncrmain.Srl=ncrproduct.Srl And NcrProduct.Pcs<>0 Where NcrMain.Branch='HO' and NCrmain.Yearcode='" + gYearcode + "' and ncrmain.Srl='" + txtsrl.text + "'"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.NewPage
    pageno = pageno + 1
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
       msqlstr = " from NCRMain " _
            & " Left Outer Join NCRProduct on ncrmain.Branch=ncrproduct.Branch and NCRMain.YearCode=Ncrproduct.YearCode " _
            & "   And ncrmain.Type=ncrproduct.type And " _
            & "   ncrmain.Srl=ncrproduct.Srl And NcrProduct.Pcs<>0 Where NcrMain.Branch='HO' and NCrmain.Yearcode='" + gYearcode + "' and ncrmain.Srl='" + txtsrl.text + "'"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from NCRMain " _
            & " Left Outer Join NCRProduct on ncrmain.Branch=ncrproduct.Branch and NCRMain.YearCode=Ncrproduct.YearCode " _
            & "   And ncrmain.Type=ncrproduct.type And " _
            & "   ncrmain.Srl=ncrproduct.Srl And NcrProduct.Pcs<>0 Where NcrMain.Branch='HO' and NCrmain.Yearcode='" + gYearcode + "' and ncrmain.Srl='" + txtsrl.text + "'"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Function

Private Sub printdoc_printdoc()
    pointerglass
    Call PrintVoucher(gYearcode, "NCR", "", txtsrl.text, printdoc.mdesignname)
    printdoc.Visible = False
    'txtcopy.Visible = True
    pointerdefault
End Sub

Private Sub txtLot_Change()
    GridComplain.TextMatrix(mRowSel, mColSel) = IIf(Trim(txtLot.text) <> 0, txtLot.text, "")
End Sub

Private Sub txtLot_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 38 Then
        If mRowSel > 1 Then
            GridComplain.RowSel = mRowSel - 1
            GridComplain.ColSel = mColSel
            GridComplain_DblClick
        End If
    ElseIf KeyCode = 40 Then
        If mRowSel < GridComplain.Rows - 1 Then
            GridComplain.RowSel = mRowSel + 1
            GridComplain.ColSel = mColSel
            GridComplain_DblClick
        End If
    ElseIf KeyCode = 37 Then
        If mColSel > 1 Then
            GridComplain.ColSel = mColSel - 1
            GridComplain.RowSel = mRowSel
            GridComplain_DblClick
        End If
    ElseIf KeyCode = 39 Then
        If mColSel < GridComplain.Cols - 1 Then
            GridComplain.ColSel = mColSel + 1
            GridComplain.RowSel = mRowSel
            GridComplain_DblClick
        End If
    ElseIf KeyCode = 13 Then
        txtLot.Visible = False
        
    End If
End Sub

Private Sub txtLot_KeyPress(KeyAscii As Integer)
If InStr("6 1", CStr(mColSel)) = 0 Then numtxt KeyAscii, txtLot
End Sub

Private Sub TxtPcs_KeyPress(KeyAscii As Integer)
    numtxt KeyAscii, TxtPcs
End Sub
