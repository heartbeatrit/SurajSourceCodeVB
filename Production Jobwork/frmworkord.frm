VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form frmworkord 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8910
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13350
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8910
   ScaleWidth      =   13350
   ShowInTaskbar   =   0   'False
   Begin VB.Frame framesuraj 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   7695
      Left            =   11400
      TabIndex        =   60
      Top             =   600
      Visible         =   0   'False
      Width           =   12735
      Begin VB.Frame Frame4 
         BackColor       =   &H00C0C0C0&
         Height          =   735
         Left            =   240
         TabIndex        =   90
         Top             =   2160
         Width           =   7335
         Begin VB.ComboBox cmbFinalStore 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   4080
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   92
            Top             =   240
            Width           =   3015
         End
         Begin VB.Label Label25 
            BackStyle       =   0  'Transparent
            Caption         =   "Final Process of Multiple Cycle in STD Plant"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   91
            Top             =   240
            Width           =   4335
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Process Cycle For STD"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3855
         Left            =   240
         TabIndex        =   78
         Top             =   3120
         Width           =   12255
         Begin VB.TextBox txtcycle 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   5640
            TabIndex        =   83
            Top             =   360
            Visible         =   0   'False
            Width           =   1215
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridcycle 
            Height          =   2775
            Left            =   360
            TabIndex        =   81
            Top             =   840
            Width           =   11535
            _ExtentX        =   20346
            _ExtentY        =   4895
            _Version        =   393216
            Rows            =   8
            RowHeightMin    =   350
            BackColorFixed  =   14737632
            BackColorBkg    =   16777215
            WordWrap        =   -1  'True
            FocusRect       =   2
            HighLight       =   2
            AllowUserResizing=   3
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin SSLProd.numtxt txtF026 
            Height          =   375
            Left            =   1440
            TabIndex        =   82
            Top             =   360
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   661
         End
         Begin XButtons.XButton cmdcycle 
            Height          =   315
            Left            =   2520
            TabIndex        =   87
            Top             =   360
            Width           =   2475
            _ExtentX        =   4366
            _ExtentY        =   556
            ForeColor       =   0
            Caption         =   "&Generate Process Cycle"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   68956
         End
         Begin VB.Label Label24 
            BackStyle       =   0  'Transparent
            Caption         =   "No. of Cycle"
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
            Left            =   240
            TabIndex        =   79
            Top             =   360
            Width           =   1455
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Lot Detail"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1935
         Left            =   240
         TabIndex        =   69
         Top             =   120
         Visible         =   0   'False
         Width           =   9135
         Begin SSLProd.numtxt txtF008 
            Height          =   315
            Left            =   1320
            TabIndex        =   77
            Top             =   1320
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF007 
            Height          =   315
            Left            =   1320
            TabIndex        =   76
            Top             =   840
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF006 
            Height          =   315
            Left            =   2520
            TabIndex        =   75
            Top             =   360
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF005 
            Height          =   315
            Left            =   960
            TabIndex        =   74
            Top             =   360
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
         End
         Begin XButtons.XButton cmdlot 
            Height          =   435
            Left            =   2040
            TabIndex        =   80
            Top             =   960
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   767
            ForeColor       =   0
            Caption         =   " Lot Create"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   68968
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridlot 
            Height          =   1575
            Left            =   3480
            TabIndex        =   86
            Top             =   240
            Width           =   5535
            _ExtentX        =   9763
            _ExtentY        =   2778
            _Version        =   393216
            RowHeightMin    =   350
            BackColorFixed  =   14737632
            BackColorBkg    =   16777215
            WordWrap        =   -1  'True
            FocusRect       =   2
            AllowUserResizing=   3
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin VB.Label Label23 
            BackStyle       =   0  'Transparent
            Caption         =   "To"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   840
            TabIndex        =   73
            Top             =   1320
            Width           =   495
         End
         Begin VB.Label Label22 
            BackStyle       =   0  'Transparent
            Caption         =   "Lot No. From"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   72
            Top             =   840
            Width           =   1215
         End
         Begin VB.Label Label21 
            BackStyle       =   0  'Transparent
            Caption         =   "Total Lot."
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
            Left            =   1560
            TabIndex        =   71
            Top             =   360
            Width           =   855
         End
         Begin VB.Label Label20 
            BackStyle       =   0  'Transparent
            Caption         =   "Lot Qty."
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
            Left            =   120
            TabIndex        =   70
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Coil Detail"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1935
         Left            =   9600
         TabIndex        =   61
         Top             =   120
         Visible         =   0   'False
         Width           =   2895
         Begin SSLProd.numtxt txtF004 
            Height          =   315
            Left            =   1320
            TabIndex        =   67
            Top             =   1320
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF003 
            Height          =   315
            Left            =   1320
            TabIndex        =   66
            Top             =   840
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF002 
            Height          =   315
            Left            =   1320
            TabIndex        =   65
            Top             =   360
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin VB.Label Label19 
            BackStyle       =   0  'Transparent
            Caption         =   "Lot"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   2040
            TabIndex        =   68
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label18 
            BackStyle       =   0  'Transparent
            Caption         =   "Coil to Make"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   64
            Top             =   1320
            Width           =   1215
         End
         Begin VB.Label Label16 
            BackStyle       =   0  'Transparent
            Caption         =   "From Coil"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   63
            Top             =   840
            Width           =   975
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Total Coil "
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   62
            Top             =   360
            Width           =   1095
         End
      End
      Begin XButtons.XButton cmdsurajaccept 
         Height          =   465
         Left            =   10200
         TabIndex        =   84
         Top             =   7080
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "frmworkord.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   68948
      End
      Begin XButtons.XButton cmdsurajcancel 
         Height          =   465
         Left            =   11295
         TabIndex        =   85
         Top             =   7080
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "frmworkord.frx":03D2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   68948
      End
      Begin VB.Shape Shape4 
         Height          =   7695
         Left            =   0
         Top             =   0
         Width           =   12735
      End
   End
   Begin SSLProd.addon prodaddon 
      Height          =   5055
      Left            =   12840
      TabIndex        =   59
      Top             =   2280
      Visible         =   0   'False
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   8916
   End
   Begin SSLProd.addon addon 
      Height          =   5055
      Left            =   12600
      TabIndex        =   58
      Top             =   1680
      Visible         =   0   'False
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   8916
   End
   Begin VB.Frame framefooter 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   450
      Left            =   10
      TabIndex        =   24
      Top             =   8400
      Width           =   13300
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   9960
         TabIndex        =   26
         Top             =   15
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "frmworkord.frx":092C
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69036
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12165
         TabIndex        =   27
         Top             =   15
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "frmworkord.frx":0E86
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69036
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   11040
         TabIndex        =   28
         Top             =   15
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "frmworkord.frx":13E0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69036
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   10800
         TabIndex        =   29
         Top             =   10
         Visible         =   0   'False
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "frmworkord.frx":193A
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69036
      End
      Begin XButtons.XButton cmdaddon 
         Height          =   420
         Left            =   255
         TabIndex        =   25
         Top             =   15
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   741
         ForeColor       =   0
         Caption         =   "&AddOn"
         Picture         =   "frmworkord.frx":1E94
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69036
      End
      Begin XButtons.XButton cmdsurajdet 
         Height          =   420
         Left            =   1515
         TabIndex        =   56
         Top             =   15
         Visible         =   0   'False
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   741
         ForeColor       =   0
         Caption         =   "&Lot And Other Detail"
         Picture         =   "frmworkord.frx":4A2E
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69036
      End
      Begin VB.Shape Shape5 
         Height          =   495
         Left            =   360
         Top             =   0
         Width           =   13335
      End
   End
   Begin VB.Frame framehead 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   2175
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   12975
      Begin VB.ComboBox cmbparent 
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
         ItemData        =   "frmworkord.frx":75C8
         Left            =   5640
         List            =   "frmworkord.frx":75DB
         Style           =   2  'Dropdown List
         TabIndex        =   57
         Top             =   1350
         Width           =   975
      End
      Begin VB.ComboBox cmbfinishunit2 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9600
         TabIndex        =   52
         Tag             =   "PROD"
         Top             =   900
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.TextBox txtfinishname 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6720
         TabIndex        =   46
         Text            =   "Text5"
         Top             =   450
         Width           =   3735
      End
      Begin SSLProd.allocation allocationf 
         Height          =   2175
         Left            =   10680
         TabIndex        =   23
         Top             =   0
         Width           =   2295
         _ExtentX        =   4260
         _ExtentY        =   3201
      End
      Begin VB.TextBox txtwonumber 
         Appearance      =   0  'Flat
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
         Left            =   5640
         TabIndex        =   22
         Text            =   "Text4"
         Top             =   0
         Width           =   1335
      End
      Begin SSLProd.numtxt txtfinishqty 
         Height          =   315
         Left            =   5640
         TabIndex        =   21
         Top             =   900
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
      End
      Begin SSLProd.datecontrol wodate 
         Height          =   315
         Left            =   7920
         TabIndex        =   20
         Top             =   0
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
      End
      Begin VB.TextBox txtParent 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6720
         TabIndex        =   19
         Text            =   "Text8"
         ToolTipText     =   "Press Double Click here for Select Order/WorkOrder as per Parent"
         Top             =   1350
         Width           =   3735
      End
      Begin VB.TextBox txtwodescr 
         Appearance      =   0  'Flat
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
         Left            =   5640
         TabIndex        =   18
         Text            =   "Text7"
         Top             =   1800
         Width           =   4815
      End
      Begin VB.TextBox txtfinishcode 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5640
         TabIndex        =   17
         Text            =   "Text5"
         Top             =   450
         Width           =   975
      End
      Begin VB.TextBox txtdescr 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1800
         TabIndex        =   9
         Text            =   "Text3"
         Top             =   1560
         Width           =   1575
      End
      Begin VB.TextBox txtlastsrl 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1800
         TabIndex        =   8
         Text            =   "Text2"
         Top             =   960
         Width           =   855
      End
      Begin VB.TextBox txtsrl 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1800
         TabIndex        =   7
         Text            =   "Text1"
         Top             =   480
         Width           =   855
      End
      Begin SSLProd.datecontrol datedoc 
         Height          =   315
         Left            =   1800
         TabIndex        =   6
         Top             =   0
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
      End
      Begin SSLProd.numtxt txtfinishqty2 
         Height          =   315
         Left            =   8400
         TabIndex        =   53
         Tag             =   "PROD"
         Top             =   900
         Visible         =   0   'False
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
      End
      Begin SSLProd.numtxt txtfinishconverter 
         Height          =   315
         Left            =   7680
         TabIndex        =   54
         Tag             =   "PROD"
         Top             =   900
         Visible         =   0   'False
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
      End
      Begin VB.Label lblfinishunit 
         BackStyle       =   0  'Transparent
         Caption         =   "UOM"
         Height          =   255
         Left            =   7080
         TabIndex        =   55
         Top             =   900
         Width           =   495
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "W.O.Description"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3960
         TabIndex        =   16
         Top             =   1800
         Width           =   1455
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Quantity"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3960
         TabIndex        =   15
         Top             =   900
         Width           =   1215
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7200
         TabIndex        =   14
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Parent"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3960
         TabIndex        =   13
         Top             =   1350
         Width           =   1335
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Code"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3960
         TabIndex        =   12
         Top             =   450
         Width           =   1215
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "W.O.Number"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3960
         TabIndex        =   11
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Description"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   1560
         Width           =   1575
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Serial Number"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Last Serial Number"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Width           =   1695
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Document Date"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   0
         Width           =   1575
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5580
      Left            =   120
      TabIndex        =   0
      Top             =   2805
      Width           =   12975
      _ExtentX        =   22886
      _ExtentY        =   9843
      _Version        =   393216
      Tab             =   1
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Routings"
      TabPicture(0)   =   "frmworkord.frx":75FD
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "cmdaddprocess"
      Tab(0).Control(1)=   "cmdeleteprocess"
      Tab(0).Control(2)=   "GridProcess"
      Tab(0).Control(3)=   "cmdChangeProcess"
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Material / Labour"
      TabPicture(1)   =   "frmworkord.frx":7619
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "cmdEditItem"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "cmddeleteitem"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "cmdadditem"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "gridprod"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "frameprod"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).ControlCount=   5
      TabCaption(2)   =   "Other Detail"
      TabPicture(2)   =   "frmworkord.frx":7635
      Tab(2).ControlEnabled=   0   'False
      Tab(2).ControlCount=   0
      Begin VB.Frame frameprod 
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   3255
         Left            =   1560
         TabIndex        =   35
         Tag             =   "PROD"
         Top             =   1080
         Visible         =   0   'False
         Width           =   9255
         Begin VB.TextBox txtsno 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1440
            TabIndex        =   47
            Tag             =   "PROD"
            Top             =   360
            Width           =   975
         End
         Begin VB.ComboBox cmbitemname 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   1440
            TabIndex        =   44
            Tag             =   "PROD"
            Top             =   1320
            Width           =   4455
         End
         Begin VB.ComboBox cmbitemcode 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   1440
            TabIndex        =   43
            Tag             =   "PROD"
            Top             =   840
            Width           =   1695
         End
         Begin SSLProd.allocation allocation 
            Height          =   1575
            Left            =   6120
            TabIndex        =   42
            Tag             =   "PROD"
            Top             =   720
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   3413
         End
         Begin XButtons.XButton cmdAccept 
            Height          =   405
            Left            =   6840
            TabIndex        =   36
            Tag             =   "PROD"
            Top             =   2640
            Width           =   1110
            _ExtentX        =   1958
            _ExtentY        =   714
            ForeColor       =   0
            Caption         =   "&Accept"
            Picture         =   "frmworkord.frx":7651
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   69114
         End
         Begin XButtons.XButton cmdDiscard 
            Height          =   405
            Left            =   7935
            TabIndex        =   37
            Tag             =   "PROD"
            Top             =   2640
            Width           =   1110
            _ExtentX        =   1958
            _ExtentY        =   714
            ForeColor       =   0
            Caption         =   "&Cancel"
            Picture         =   "frmworkord.frx":7A23
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   69114
         End
         Begin SSLProd.numtxt txtqty 
            Height          =   315
            Left            =   1440
            TabIndex        =   48
            Tag             =   "PROD"
            Top             =   1920
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
         End
         Begin XButtons.XButton XButton4 
            Height          =   405
            Left            =   240
            TabIndex        =   50
            Tag             =   "PROD"
            Top             =   2640
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   714
            ForeColor       =   0
            Caption         =   "&Product Addon"
            Picture         =   "frmworkord.frx":7F7D
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   69114
         End
         Begin SSLProd.numtxt txtQty2 
            Height          =   315
            Left            =   4560
            TabIndex        =   93
            Tag             =   "PROD"
            Top             =   1920
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
         End
         Begin VB.Label Label26 
            BackStyle       =   0  'Transparent
            Caption         =   "2nd Qty. (Pcs.)"
            Height          =   375
            Left            =   3360
            TabIndex        =   94
            Top             =   1920
            Width           =   1095
         End
         Begin VB.Label lblunit 
            BackStyle       =   0  'Transparent
            Caption         =   "Product Unit"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   3240
            TabIndex        =   51
            Top             =   840
            Width           =   1215
         End
         Begin VB.Line Line1 
            X1              =   120
            X2              =   9120
            Y1              =   2520
            Y2              =   2520
         End
         Begin VB.Label Label17 
            BackStyle       =   0  'Transparent
            Caption         =   "Qty."
            Height          =   375
            Left            =   360
            TabIndex        =   49
            Top             =   1920
            Width           =   1095
         End
         Begin VB.Label Label15 
            BackStyle       =   0  'Transparent
            Caption         =   "Allocation"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   6120
            TabIndex        =   41
            Top             =   360
            Width           =   1335
         End
         Begin VB.Label Label13 
            BackStyle       =   0  'Transparent
            Caption         =   "Item Name"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   40
            Top             =   1320
            Width           =   1335
         End
         Begin VB.Label Label12 
            BackStyle       =   0  'Transparent
            Caption         =   "Item Code"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            TabIndex        =   39
            Top             =   840
            Width           =   1215
         End
         Begin VB.Label Label11 
            BackStyle       =   0  'Transparent
            Caption         =   "Sno."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   38
            Top             =   360
            Width           =   1215
         End
         Begin VB.Shape Shape3 
            BackStyle       =   1  'Opaque
            Height          =   3015
            Left            =   120
            Top             =   120
            Width           =   9015
         End
         Begin VB.Shape Shape2 
            BackColor       =   &H00808080&
            BackStyle       =   1  'Opaque
            Height          =   3255
            Left            =   0
            Top             =   0
            Width           =   9255
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridprod 
         Height          =   4575
         Left            =   240
         TabIndex        =   30
         Top             =   480
         Width           =   12495
         _ExtentX        =   22040
         _ExtentY        =   8070
         _Version        =   393216
         RowHeightMin    =   350
         BackColorFixed  =   14737632
         BackColorBkg    =   16777215
         WordWrap        =   -1  'True
         AllowUserResizing=   3
         Appearance      =   0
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
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin XButtons.XButton cmdadditem 
         Height          =   315
         Left            =   240
         TabIndex        =   31
         Top             =   5160
         Width           =   945
         _ExtentX        =   1667
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Add New"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69112
      End
      Begin XButtons.XButton cmddeleteitem 
         Height          =   315
         Left            =   2040
         TabIndex        =   32
         Top             =   5160
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Delete"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69112
      End
      Begin XButtons.XButton cmdaddprocess 
         Height          =   315
         Left            =   -74760
         TabIndex        =   33
         Top             =   5160
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&New Process"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69112
      End
      Begin XButtons.XButton cmdeleteprocess 
         Height          =   315
         Left            =   -72120
         TabIndex        =   34
         Top             =   5160
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Delete Process"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69112
      End
      Begin XButtons.XButton cmdEditItem 
         Height          =   315
         Left            =   1200
         TabIndex        =   89
         Top             =   5160
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Edit"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69112
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridProcess 
         Height          =   4575
         Left            =   -74760
         TabIndex        =   95
         Top             =   480
         Width           =   12615
         _ExtentX        =   22251
         _ExtentY        =   8070
         _Version        =   393216
         Cols            =   12
         FixedCols       =   0
         RowHeightMin    =   350
         BackColorFixed  =   14737632
         BackColorBkg    =   16777215
         WordWrap        =   -1  'True
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   $"frmworkord.frx":AB17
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
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   12
      End
      Begin XButtons.XButton cmdChangeProcess 
         Height          =   315
         Left            =   -73560
         TabIndex        =   96
         Top             =   5160
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Change Process"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   69112
      End
   End
   Begin XButtons.XButton cmdexit 
      Height          =   400
      Left            =   12925
      TabIndex        =   45
      Top             =   15
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "frmworkord.frx":ABA6
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   68946
   End
   Begin VB.Label lblentrymode 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Label25"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   9720
      TabIndex        =   88
      Top             =   120
      Width           =   3015
   End
   Begin VB.Label lblheading 
      BackStyle       =   0  'Transparent
      Caption         =   "Work Order"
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
      Left            =   120
      TabIndex        =   10
      Top             =   120
      Width           =   9015
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   495
      Left            =   0
      Top             =   1
      Width           =   13335
   End
   Begin VB.Shape shapeform 
      Height          =   8895
      Left            =   0
      Top             =   0
      Width           =   13335
   End
End
Attribute VB_Name = "frmworkord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim msqlstr As String
    Dim rsWork As New ADODB.Recordset, rsItemCode As New ADODB.Recordset
    Dim rsItemName As New ADODB.Recordset, rsAllocation As New ADODB.Recordset
    Dim rsAddon As New ADODB.Recordset
    Dim entrymodep As String, mPartyCode As String, mTouchValue As String
    Dim mRow As Integer, mRowSel As Integer, mColSel As Integer
    Dim mEntryType As String, mvauto As Boolean
    
    Public EntryMode As String, mYearCode As String, mType As String
    Public mprefix As String, msrl As String, mTypeLot As String
    Dim mSno As String, i As Integer, x As Integer, mX As Integer
    Dim mProcess As String, mMachine As String, mLabour As String
    Dim mTempFile As String, mTempAlloc As String, mTempProc As String
    Dim mPickFrom As String, mWONo As String, mFormOpen As Boolean

Private Sub addon_addonaccept()
    addon.Visible = False
End Sub

Private Sub cmdadditem_Click()
    entrymodep = "Add"
    lockcontroltagwise frmworkord, False, ""
    frameprod.Visible = True
    txtsno.text = FindSno(gridprod.TextMatrix(gridprod.Rows - 1, 1))
    cmbItemCode.text = ""
    cmbitemname.text = ""
    txtqty.GetData 0
End Sub

Private Sub cmdaddon_Click()
    addon.Top = (frmworkord.Height - addon.Height) / 2
    addon.Left = (frmworkord.Width - addon.Width) / 2
    addon.mSno = txtsno.text
    addon.Visible = True
End Sub

Private Sub cmdprodaddon_Click()
    prodaddon.Top = (frmworkord.Height - prodaddon.Height) / 2
    prodaddon.Left = (frmworkord.Width - prodaddon.Width) / 2
    prodaddon.mSno = txtsno.text
    prodaddon.Visible = True
End Sub

Private Sub cmdaddprocess_Click()
    'frmpickdata.mRepCode = ""
    'frmpickdata.Tag = "WOProcess"
    'frmpickdata.mRepStr = "select processcode from processmaster order by processcode"
    'frmpickdata.Show vbModal
    'With frmpickdata
    '    If .Tag <> "" Then
    '        If GridProcess.TextMatrix(1, 1) <> "" Then
    '            GridProcess.Rows = GridProcess.Rows + 1
    '            mRow = GridProcess.Rows - 1
    '        Else
    '            mRow = 1
    '        End If
    '        GridProcess.TextMatrix(mRow, 2) = .Tag
    '        GridProcess.TextMatrix(mRow, 1) = mRow
    '    End If
    'End With
    'Unload frmpickdata
    With FrmMachinePlan
        .txtDely = ""
        .cmbMachine.ListIndex = -1
        .CmbProcess.ListIndex = -1
        .CmbStore.ListIndex = -1
        .txtTargetDate.Value = Date
        .txtQtyEqsn.text = ""
        .cmbPQty.ListIndex = -1
        .lblProcess.Visible = False: .cmbPQty.Visible = False
        .Show vbModal
        If .Tag <> "" Then
            'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark|Pro No.|Qty
            If GridProcess.Rows = 2 Then If GridProcess.TextMatrix(1, 1) = "" Then GridProcess.Rows = 1
            GridProcess.AddItem CStr(GridProcess.Rows) + vbTab _
                & .CmbProcess.text + vbTab _
                & .CmbProcess.text + vbTab _
                & FindValue("Select IsNull(Code,'') from Stores where Name='" + .CmbStore.text + "' And Branch='" + gBranch + "'") + vbTab _
                & .CmbStore.text + vbTab _
                & FindValue("Select IsNull(Code,'') from Machines where Name='" + .cmbMachine.text + "' and Branch='" + gBranch + "'") + vbTab _
                & .cmbMachine.text + vbTab _
                & MMddYY(.txtTargetDate.Value) + vbTab _
                & CStr(Val(.txtDely.text)) + vbTab _
                & .txtQtyEqsn.text + vbTab _
                & .cmbPQty.text + vbTab _
                & CStr(Val(.txtqty.text))
            GridProcess.FixedRows = 1
            
            If Val(.cmbPQty.text) <> 0 Then
                For i = 1 To GridCycle.Rows - 1
                    If i = Val(.cmbPQty.text) Then
                        GridCycle.TextMatrix(i, 8) = .cmbMachine.text
                    End If
                Next
            End If
            
        End If
    End With
    
    
    
End Sub

Private Sub cmdcycle_Click()
    If txtF026.text <= 0 Then
        txtF026.SetFocus
        Exit Sub
    End If
    If txtF026.text > 10 Then
        MsgBox "Dear User, Process cycle not accept greater then 10", vbOKOnly + vbInformation
        Exit Sub
    End If
    GridCycle.Rows = txtF026.text + 1
    For i = 1 To GridCycle.Rows - 1
        GridCycle.TextMatrix(i, 0) = i
    Next
End Sub

Private Sub cmdChangeProcess_Click()
    mRow = GridProcess.RowSel
    If mRow = 0 Then Exit Sub
    
    With FrmMachinePlan
        ComboDataSelect .CmbProcess, GridProcess.TextMatrix(mRow, 2)
        ComboDataSelect .cmbMachine, GridProcess.TextMatrix(mRow, 6)
        ComboDataSelect .CmbStore, GridProcess.TextMatrix(mRow, 4)
        .txtTargetDate.Value = GridProcess.TextMatrix(mRow, 7)
        .txtQtyEqsn.text = GridProcess.TextMatrix(mRow, 9)
        .txtDely.text = GridProcess.TextMatrix(mRow, 8)
        ComboDataSelect .cmbPQty, GridProcess.TextMatrix(mRow, 10)
        .txtqty.text = Val(GridProcess.TextMatrix(mRow, 11))
        .lblProcess.Visible = False: .cmbPQty.Visible = False
        
        If GridProcess.TextMatrix(mRow, 6) = "" Then .cmbMachine.ListIndex = -1
        If GridProcess.TextMatrix(mRow, 4) = "" Then .CmbStore.ListIndex = -1
        
        .Show vbModal
        If .Tag <> "" Then
            GridProcess.TextMatrix(mRow, 1) = .CmbProcess.text
            GridProcess.TextMatrix(mRow, 2) = .CmbProcess.text
            GridProcess.TextMatrix(mRow, 3) = FindValue("Select IsNull(Code,'') from Stores where Name='" + .CmbStore.text + "' And Branch='" + gBranch + "'")
            GridProcess.TextMatrix(mRow, 4) = .CmbStore.text
            GridProcess.TextMatrix(mRow, 5) = FindValue("Select IsNull(Code,'') from Machines where Name='" + .cmbMachine.text + "' and Branch='" + gBranch + "'")
            GridProcess.TextMatrix(mRow, 6) = .cmbMachine.text
            GridProcess.TextMatrix(mRow, 7) = MMddYY(.txtTargetDate.Value)
            GridProcess.TextMatrix(mRow, 8) = CStr(Val(.txtDely.text))
            GridProcess.TextMatrix(mRow, 9) = .txtQtyEqsn.text
            GridProcess.TextMatrix(mRow, 10) = .cmbPQty.text
            GridProcess.TextMatrix(mRow, 11) = CStr(Val(.txtqty.text))
        End If
    End With
End Sub

Private Sub cmdeleteprocess_Click()
    With GridProcess
        If .Row = 0 Then Exit Sub
        mRow = .RowSel
        If .Rows = 2 Then
            .Rows = 1
            .Rows = 2
            .FixedRows = 1
        Else
            .RemoveItem (mRow)
            For i = 1 To GridProcess.Rows - 1
                GridProcess.TextMatrix(i, 1) = i
            Next
        End If
    End With
End Sub

Private Sub cmdlot_Click()
    If txtF005.text <= 0 Or txtF006.text <= 0 Or txtF007.text <= 0 Or txtF008.text <= 0 Then
        MsgBox "Dear " + gUser + ", Please enter Lot Qty, Total Lot, From To Lot Qty Proper", vbOKOnly + vbInformation
        Exit Sub
    End If
    If txtF007.text > txtF008.text Then
        MsgBox "Dear " + gUser + ", Starting Lot no. not accept greater then Ending Lot No."
        txtF008.SetFocus
        Exit Sub
    End If
    Dim mkgs As Currency
    If txtfinishqty.text > 0 And txtfinishqty2.text > 0 Then mkgs = Round(txtfinishqty.text / txtfinishqty2.text, 3)
    With GridLot
        .Rows = 1
        For i = txtF007.text To txtF008.text
            .Rows = .Rows + 1
            mRow = .Rows - 1
            .TextMatrix(mRow, 1) = docnofillzero(Trim(Str(i)), 3)
            .TextMatrix(mRow, 2) = txtF005.text
            .TextMatrix(mRow, 3) = mkgs
        Next
        If .Rows > 1 Then .FixedRows = 1
    End With
End Sub

Private Sub cmdsurajaccept_Click()
    If mType = "WST" And cmbFinalStore.ListIndex = -1 Then
        MsgBox "Dear " + gUser + ", No Final process selected for STD Plant", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If txtF026.text > 0 Then
        Dim n As Integer
        Dim mDft As String
        With GridCycle
            For i = 1 To .Rows - 1
                For n = 3 To .Cols - 1
                    mDft = FindValue("Select Dft from Allocated Where Code='" + txtfinishcode.text + "' and Descr='" + .TextMatrix(0, n) + "'")
                    If .TextMatrix(i, n) = "" Then
                        MsgBox "Dear " + gUser + "," + .TextMatrix(0, n) + " " + .TextMatrix(i, n) + "  in Process Stage " + Trim(Str(n - 1)) + " is blank. Can't Accept.", vbOKOnly + vbInformation
                        Exit Sub
                    End If
                Next
            Next
        End With
    End If
    framesuraj.Visible = False
End Sub

Private Sub cmdsurajcancel_Click()
    framesuraj.Visible = False
End Sub

Private Sub cmdsurajdet_Click()
    framesuraj.Top = (frmworkord.Height - framesuraj.Height) / 2
    framesuraj.Left = (frmworkord.Width - framesuraj.Width) / 2
    framesuraj.Visible = True
End Sub

Private Sub Form_Load()
    frmmain.MousePointer = vbHourglass
    formcenter frmworkord
    DateDoc.getdate Date
    DateDoc.periodcheck = ""
    mType = gType
    mYearCode = gYearcode
    EntryMode = gEntrymode
    
    If gEntrymode = "Edit" Then
        msrl = gSrl
        mprefix = gPrefix
    End If
    Call comboboxaddfromdata(cmbItemCode, "select code from itemmaster where flag='L' order by code", "code")
    Call comboboxaddfromdata(cmbitemname, "select name from itemmaster where flag='L' order by name", "name")
    Call comboboxaddfromdata(cmbFinalStore, "select name from stores where branch='" + gBranch + "'", "name")
    
    Call txtboxtextblank(frmworkord)
    Call griddataentryheadingset("DataEntry - MFG Process", gridprod)
    
    Call addon.variabledefine(gYearcode, "WO", mType, mprefix, msrl)
    Call prodaddon.variabledefine(gYearcode, "@D", mType, mprefix, msrl)
    Call addon.GetData("WO", mType)
    Call prodaddon.GetData("WO", mType)
    
    rsItemCode.CursorLocation = adUseClient
    rsItemCode.Open "select code,grp,name,unit,cansale,canpurch,CanMfg,QAReqd from itemmaster order by code", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    rsItemName.CursorLocation = adUseClient
    rsItemName.Open "select code,grp,name,unit,cansale,canpurch,CanMfg,QAReqd from itemmaster order by name", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    
    defvartrtype
    mTempFile = TempFileCreate("workorderstk", "")
    mTempAlloc = tempfileallocation
    mTempProc = TempFileCreate("WorkOrderProcess", "")
    frmmain.MousePointer = vbDefault
    cmbparent.ListIndex = 3
    gridheading
        
    If EntryMode = "Add" Then
        lblentrymode.Caption = "Add Mode"
    ElseIf EntryMode = "Edit" Then
        lblentrymode.Caption = "Edit Mode"
    ElseIf EntryMode = "Delete" Then
        lblentrymode.Caption = "Edit Mode"
    Else
        lblentrymode.Caption = "View/Print Mode"
    End If
    If gCompany = "SURAJ" Then
        cmdsurajdet.Visible = True
        If mType = "WRK" Then mTypeLot = "WPL"
        If mType = "WST" Then mTypeLot = "WSL"
        If mType = "WMP" Then mTypeLot = "WML"
    End If
    defvartrtype
    TxtLastSrl.text = FindValue("Select IsNull(Max(Srl),'') from WorkOrder where Type='" + mType + "'")
    
    Load FrmMachinePlan
End Sub

Private Sub Form_Activate()
    If mFormOpen = False Then
        If EntryMode <> "Add" Then GetDataEdit
        DateDoc.datesetfocus
    End If
    mFormOpen = True
End Sub

Private Sub allocation_nextsetfocus()
    txtqty.SetFocus
End Sub

Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        rsItemCode.MoveFirst
        rsItemCode.Find ("code='" & cmbItemCode.text & "'")
        If rsItemCode.EOF = False Then
            If entrymodep = "Add" Then
                cmbitemname.text = rsItemCode.Fields("name")
                lblunit.Caption = rsItemCode.Fields("unit")
                Call allocation.GetData(cmbItemCode.text)
                allocation.GetFirstRow
            End If
        End If
    End If
End Sub

Private Sub cmbreason_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
    End If
End Sub

Private Sub cmdaccept_Click()
    If cmbItemCode.text = "" Then
        cmbItemCode.SetFocus
        Exit Sub
    End If
    If cmbitemname.text = "" Then
        cmbitemname.SetFocus
        Exit Sub
    End If
    If txtqty.text = 0 Then
        txtqty.SetFocus
        Exit Sub
    End If
    If lblunit.Caption = "" Then
        MsgBox "Dear User, Please check product unit not found", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    allocation.CheckBlankGrid
    If allocation.mblankgrid = True Then
        MsgBox "Dear User, Allocation not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim rsStock As New ADODB.Recordset
    If entrymodep = "Add" Then
        rsStock.CursorLocation = adUseClient
        rsStock.Open "select * from " + mTempFile + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        rsStock.AddNew
    Else
        rsStock.CursorLocation = adUseClient
        rsStock.Open "select * from " + mTempFile + " where sno='" + txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
        If rsStock.EOF = True Then
            rsStock.Close
            rsStock.CursorLocation = adUseClient
            rsStock.Open "select * from " + mTempFile + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            rsStock.AddNew
        End If
    End If
    With rsStock
        Call NullValueChange(rsStock)
        !Yearcode = gYearcode
        !MainType = "IV"
        !SubType = "WO"
        !Type = mType
        !srl = msrl
        !Branch = gBranch
        !sno = txtsno.text
        !Code = cmbItemCode.text
        !Qty = txtqty.text
        !Qty2 = txtqty2.text
        !Unit2 = "Pcs"
        rsItemCode.MoveFirst
        rsItemCode.Find ("code='" + cmbItemCode.text + "'")
        If rsItemCode.EOF = False Then !Unit = rsItemCode!Unit
        Call allocation.SaveData(rsStock)
        .Update
        Call prodaddon.TempSaveData("IM", "WO", mType, mprefix, msrl, txtsno.text, cmbItemCode.text)
    End With
    rsStock.Close
    Call griddataentrysetting("DataEntry - WorkOrder RM", " from " + mTempFile + " as a inner join itemmaster on itemmaster.code=a.code order by sno", gridprod)
    frameprod.Visible = False
    Call lockcontroltagwise(frmworkord, True, "")
End Sub

Private Sub cmddiscard_Click()
    frameprod.Visible = False
    Call lockcontroltagwise(frmworkord, True, "")
End Sub

Private Sub cmdexit_Click()
    rsItemCode.Close
    rsItemName.Close
    DropTable mTempFile
    DropTable mTempAlloc
    DropTable mTempProc
    prodaddon.deletetempfile
    Unload FrmMachinePlan
    Unload frmmain
End Sub

Private Sub cmdSave_Click()
    If txtfinishcode.text = "" Or txtfinishname.text = "" Then
        MsgBox "Dear " + gUser + ", No finish item selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If txtfinishqty.text <= 0 Then
        MsgBox "Dear " + gUser + ",Finish qty not accepted zero", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If gCompany = "SURAJ" Then
        If txtParent.text = "" Then
            MsgBox "Dear " + gUser + ", No parent selected", vbOKOnly + vbInformation
            Exit Sub
        End If
        If txtfinishqty2.text = 0 Then
            MsgBox "Dear " + gUser + ", Pcs or Second QTy not entered", vbOKOnly + vbInformation
            Exit Sub
        End If
        allocationf.CheckBlankGrid
        If allocationf.mblankgrid = True Then
            MsgBox "Dear " + gUser + ", Blank Allocation not accepted", vbInformation + vbInformation
            Exit Sub
        End If
        
        If Val(FindValue("Select Count(*) from " + mTempFile)) = 0 Then
            MsgBox "Dear " + gUser + ", Raw Material not added. Can't Accept", vbOKOnly + vbInformation
            Exit Sub
        End If
        
    End If
    
    If gEntrymode = "Add" Then
        mYearCode = gYearcode
        mprefix = getprefix("M", DateDoc.mDocDate)
        txtsrl.text = Val(FindValue("Select IsNull(Max(Srl),'') from WorkOrder where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "'")) + 1
        If Len(txtsrl.text) < 6 Then txtsrl.text = PAD(txtsrl.text, 6, "0")
        'If gCompany <> "SURAJ" Then txtSrl.text = FindDocno("select isnull(max(srl),'') as srl from WorkOrder where yearcode='" + mYearCode + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
        If mvauto = False Then
            txtsrl.text = ""
            With frmdocno
                .mType = mType
                .mprefix = mprefix
                .mtable = "Workorder"
                .mDocDate = DateDoc.mDocDate
                .Show vbModal
                If .Tag <> "" Then
                    txtsrl.text = .Tag
                End If
            End With
            Unload frmdocno
        End If
        If txtsrl.text = "" Then
            Exit Sub
        End If
        SaveData
    Else
        SaveData
    End If
End Sub

Private Sub txtnarr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdAddon.SetFocus
End Sub

Public Function SaveData()
    Dim mTouchdate As String
    Dim mTouchdate1 As String
    Dim mTime As String
    msrl = txtsrl.text
    
    
    Me.MousePointer = vbHourglass
    Set rsWork = Nothing
    rsWork.CursorLocation = adUseClient
    rsWork.Open "select getdate() as touchdate", CnnDatabase, adOpenStatic, adLockReadOnly
    mTouchdate = Format(rsWork!touchdate, "dd/mm/yyyy")
    mTouchValue = Format(rsWork!touchdate, "hh:mm:ss")
    mTouchValue = Mid(mTouchdate, 7, 4) + Mid(mTouchdate, 4, 2) + Mid(mTouchdate, 1, 2) + Mid(mTouchValue, 1, 2) + Mid(mTouchValue, 4, 2)
    mTouchdate = rsWork!touchdate
    mTouchdate1 = Format(rsWork!touchdate, "mm/dd/yyyy") + " " + Format(rsWork!touchdate, "hh:mm:ss")
    rsWork.Close
    
    Dim mDate As String
    mDate = Format(DateDoc.mDocDate, "mm/dd/yyyy")
    
    CnnDatabase.BeginTrans
    
    DeleteData "WorkOrder", "", "yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    DeleteData "WorkOrderStk", "", "yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    DeleteData "WorkOrderProcess", "", "yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    DeleteData "AddonWO", "", "yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    DeleteData "Addon@D", "", "yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    
    If gCompany = "SURAJ" Then
        DeleteData "WorkOrder", "", "yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mTypeLot + "' and left(srl,4)='" + Right(msrl, 4) + "'"
        DeleteData "AddonWO", "", "yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mTypeLot + "' and left(srl,4)='" + Right(msrl, 4) + "'"
    End If
    
    If cmbparent.text = "S.O." Then
        mPartyCode = FindValue("select Party from ordersstk where yearcode+type+prefix+Sno+srl='" + txtParent.text + "'")
    Else
        mPartyCode = FindValue("select Party from workorder where yearcode+type+prefix+sno+Srl='" + txtParent.text + "'")
    End If
    
    'WorkOrder
    OpenRsAdd rsWork, "", "select * from workorder where 1=2"
    With rsWork
        .AddNew
        NullValueChange rsWork
        !Party = mPartyCode
        !Branch = gBranch
        !SubType = "WO"
        !Prefix = mprefix
        !Code = txtfinishcode.text
        !wodate = DateDoc.mDocDate
        !Qty = txtfinishqty.text
        !Qty2 = Val(txtfinishqty2.text)
        !Priority = "Low"
        !TouchValue = mTouchValue
        !AuthIds = gUser
        !zQty = Trim(Str(txtfinishqty.text))
        !Docdate = DateDoc.mDocDate
        !MainType = "IV"
        !Type = mType
        !srl = msrl
        !Wono = TxtWoNumber.text
        !WODesc = txtwodescr.text
        !WOParent = txtParent.text
        !ReqDate = DateDoc.mDocDate
        !Authorise = "A00"
        !WOAction = "A"
        !Yearcode = gYearcode
        !HWSerial = gHWSerial
        !RevNo = "00001"
        allocationf.SaveData rsWork
        
        !HWSerial2 = gHWSerial2
        !RevDate = DateDoc.mDocDate
        !Pending = txtfinishqty.text
        !DeliveryDate = DateDoc.mDocDate
        !EnteredBy = gUser
        !sno = ""
        .Update
    End With
    rsWork.Close
        
    'WorkOrderStk
    msqlstr = "update " + mTempFile + " set YearCode='" + gYearcode + "',Branch='" + gBranch + "',Maintype='IV',subtype='WO',type='" + mType + "',prefix='" + mprefix + "',srl='" + msrl + "',Authorise='A00',AuthIds='" + gUser + "'," & _
              "TouchValue=" + Trim(Str(Val(mTouchValue))) + ",HWSerial='" + gHWSerial + "',CompletedDate='" + mTouchdate1 + "',TargetDate='" + mTouchdate1 + "',RevDate='" + mTouchdate1 + "',DocDate='" + Format(DateDoc.mDocDate, "mm/dd/yyyy") + "',DeliveryDate='" + mTouchdate1 + "',Party='" + mPartyCode + "',EnteredBy='" + gUser + "'"
    CnnDatabase.Execute msqlstr
    CnnDatabase.Execute "Insert into WorkOrderStk select * from " + mTempFile
    
    
    'WorkorderProcess
    OpenRsAdd rsWork, "", "select * from WorkOrderProcess where 1=2"
    For x = 1 To GridProcess.Rows - 1
        If GridProcess.TextMatrix(x, 2) <> "" Then
            With rsWork
                'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark
                '                                               5
                .AddNew
                NullValueChange rsWork
                rsWork!AuthIds = gUser
                rsWork!Authorise = "A00"
                rsWork!Branch = gBranch
                rsWork!Code = txtfinishcode.text
                rsWork!Completed = 0
                rsWork!CompletedDate = DateDoc.mDocDate
                rsWork!Docdate = DateDoc.mDocDate
                rsWork!HWSerial = gHWSerial
                rsWork!MainType = "IV"
                rsWork!Prefix = mprefix
                rsWork!Process = GridProcess.TextMatrix(x, 1)
                rsWork!ProcessType = FindValue("select ProcessType from processmaster where processcode='" + GridProcess.TextMatrix(x, 2) + "' and branch='" + gBranch + "'")
                rsWork!RevDate = DateDoc.mDocDate
                rsWork!RevNo = "00001"
                rsWork!sno = Val(GridProcess.TextMatrix(x, 0))
                rsWork!srl = msrl
                rsWork!Store = GridProcess.TextMatrix(x, 3)
                rsWork!QtyEqsn = GridProcess.TextMatrix(x, 5)
                rsWork!Dely = Val(GridProcess.TextMatrix(x, 8))
                rsWork!TargetDate = GridProcess.TextMatrix(x, 7)
                rsWork!DeliveryDate = DateAdd("d", rsWork!Dely, rsWork!TargetDate)
                rsWork!Narr = GridProcess.TextMatrix(x, 9)
                'rswork!PQty = GridProcess.TextMatrix(X, 10)
                rsWork!PQty = Val(GridProcess.TextMatrix(x, 10))
                rsWork!Qty = Val(GridProcess.TextMatrix(x, 11))
                rsWork!SubType = "WO"
                rsWork!TouchValue = mTouchValue
                rsWork!Type = mType
                rsWork!Yearcode = gYearcode
                rsWork!HWSerial2 = gHWSerial
                rsWork!EnteredBy = gUser
                .Update
            End With
        End If
    Next
    rsWork.Close
    
    'AuditTrail
    OpenRsAdd rsWork, "", "select * from " + gnTfatSet + ".dbo.AuditTrail where 1=2"
    With rsWork
        .AddNew
        NullValueChange rsWork
        !TouchValue = mTouchValue
        !Ids = gUser
        !EntryDate = mTouchdate
        !Type = mType
        !Prefix = mprefix
        !srl = msrl
        !Docdate = DateDoc.mDocDate
        !Amt = 0
        !Branch = gBranch
        !CompCode = gCompcode
        !Opmode = Mid(EntryMode, 1, 1)
        !Party = mPartyCode
        !OptionName = lblheading.Caption
        !WorkStation = "WORKORD"
        !Authorise = "A00"
        !AuthIds = gUser
        !HWSerial = gHWSerial
        .Update
    End With
    rsWork.Close
    
    'If cmbparent.text = "S.O." Then
    'CnnDatabase.Execute "Update ordersStk set ordNumber"
    
    CnnDatabase.Execute "Update ordersStk Set WoNumber='" + gYearcode + mType + mprefix + msrl + "' " _
        & " where YearCode+Type+Prefix+Sno+Srl='" + txtParent.text + "'"
    
    Call addon.SaveData(gYearcode, "IM", "WO", mType, mprefix, msrl, Trim(Str(mTouchValue)), DateDoc.mDocDate)
    Call prodaddon.SaveData(gYearcode, "IM", "WO", mType, mprefix, msrl, Trim(Str(mTouchValue)), DateDoc.mDocDate)
    
    'Addon Update For Suraj
    If gCompany = "SURAJ" Then surajdatasave
    
    Me.MousePointer = vbDefault
    
    CnnDatabase.CommitTrans
    
    If EntryMode = "Edit" Then
        cmdexit_Click
    Else
        addon.deletedatafromtmp
        cmdexit_Click
    End If
End Function

Private Function defvartrtype()
    Dim rsType As New ADODB.Recordset
    OpenRsView rsType, "DocTypes", " Code='" + mType + "' and Branch='" + gBranch + "'"
    If rsType.EOF = False Then
        frmworkord.Caption = rsType!Name + " - " + gEntrymode
        mvauto = IIf(rsType!VAuto = "Y", True, False)
        lblheading.Caption = rsType!Name
    End If
    rsType.Close
End Function

Private Sub PrintDoc_PrintDoc()
    pointerglass
    'Call printvoucher(gyearcode, gtype, gprefix, gsrl, printdoc.mdesignname)
    'printdoc.Visible = False
    pointerdefault
End Sub

Private Sub txtbatch_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtprodnarr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        cmdAccept.SetFocus
    End If
End Sub

Private Sub txtprodwonumber_DblClick()
    If mType = "MWL" Then
        frmpickdata.mRepStr = " from workorderstk as a" & _
            " inner join itemmaster on itemmaster.code=a.code" & _
            " order by a.docdate,a.type,a.srl"
    Else
        frmpickdata.mRepStr = " from workorder as a" & _
            " inner join itemmaster on itemmaster.code=a.code" & _
            " order by a.docdate,a.type,a.srl"
    End If
    frmpickdata.mRepCode = "PICKDATA - WORKORDER"
    frmpickdata.mFormOpen = frmworkord.Name
    frmpickdata.lblheading.Caption = "Pick from Work Order"
    frmpickdata.Show
End Sub

Private Sub txtprodwonumber_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub gridcycle_DblClick()
    If GridCycle.ColSel < 1 Then Exit Sub
    mRowSel = GridCycle.RowSel
    mColSel = GridCycle.ColSel
    GridCycle.Col = mColSel
    GridCycle.Row = mRowSel
    txtCycle.Height = GridCycle.CellHeight
    txtCycle.Width = GridCycle.CellWidth
    txtCycle.Top = GridCycle.Top + GridCycle.CellTop
    txtCycle.Left = GridCycle.Left + GridCycle.CellLeft
    txtCycle.Height = GridCycle.CellHeight
    txtCycle.text = GridCycle.TextMatrix(mRowSel, mColSel)
    txtCycle.Visible = True
    txtCycle.SetFocus
End Sub

Private Sub gridprod_DblClick()
    mSno = gridprod.TextMatrix(gridprod.RowSel, 1)
    Dim rsStock As New ADODB.Recordset
    OpenRsView rsStock, mTempFile, " sno='" + mSno + "'", ""
    If rsStock.EOF = False Then
        entrymodep = "Edit"
        lockcontroltagwise frmworkord, False, ""
        frameprod.Visible = True
        txtsno.text = rsStock!sno
        cmbItemCode.text = rsStock!Code
        Call allocation.GetData(cmbItemCode.text)
        Call allocation.editdata(rsStock)
        rsItemCode.MoveFirst
        rsItemCode.Find ("code='" + cmbItemCode.text + "'")
        If rsItemCode.EOF = False Then cmbitemname.text = rsItemCode.Fields("name")
        Call txtqty.GetData(Abs(rsStock!Qty))
    End If
    rsStock.Close
End Sub

Private Sub numtxt1_nextsetfocus()

End Sub

Private Sub txtcycle_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 38 Then
        If mRowSel > 1 Then
            txtCycle.Visible = False
            GridCycle.TextMatrix(mRowSel, mColSel) = IIf(Trim(txtCycle.text) <> 0, txtCycle.text, "")
            GridCycle.RowSel = mRowSel - 1
            GridCycle.ColSel = mColSel
            gridcycle_DblClick
        End If
    ElseIf KeyCode = 40 Then
        If mRowSel < GridCycle.Rows - 1 Then
            txtCycle.Visible = False
            GridCycle.TextMatrix(mRowSel, mColSel) = IIf(Trim(txtCycle.text) <> 0, txtCycle.text, "")
            GridCycle.RowSel = mRowSel + 1
            GridCycle.ColSel = mColSel
            gridcycle_DblClick
        End If
    ElseIf KeyCode = 37 Then
        If mColSel > 3 Then
            txtCycle.Visible = False
            GridCycle.TextMatrix(mRowSel, mColSel) = IIf(Trim(txtCycle.text) <> 0, txtCycle.text, "")
            GridCycle.ColSel = mColSel - 1
            GridCycle.RowSel = mRowSel
            gridcycle_DblClick
        End If
    ElseIf KeyCode = 39 Then
        If mColSel < GridCycle.Cols - 1 Then
            txtCycle.Visible = False
            GridCycle.TextMatrix(mRowSel, mColSel) = IIf(Trim(txtCycle.text) <> 0, txtCycle.text, "")
            GridCycle.ColSel = mColSel + 1
            GridCycle.RowSel = mRowSel
            gridcycle_DblClick
        End If
    End If
End Sub

Private Sub txtcycle_GotFocus()
    txtCycle.SelLength = Len(Trim(txtCycle.text))
End Sub

Private Sub txtfinishcode_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtfinishqty_LostFocus()
    Call allocationf.UnitConvertion(txtfinishcode.text, mType, mprefix, msrl, "00999", txtfinishqty, txtfinishqty2, lblfinishunit.Caption, cmbfinishunit2.text, mTempAlloc, True)
End Sub

Private Sub txtfinishqty2_LostFocus()
    If Val(txtfinishqty.text) = 0 Then Call allocationf.UnitConvertion(txtfinishcode.text, mType, mprefix, msrl, "00999", txtfinishqty, txtfinishqty2, lblfinishunit.Caption, cmbfinishunit2.text, mTempAlloc, False)
End Sub

Private Sub txtparent_DblClick()
    If cmbparent.text = "" Then Exit Sub
    frmpickdata.mRepCode = ""
    If cmbparent.text = "W.O." Then
        mPickFrom = "WorkOrder"
        frmpickdata.Tag = "WOWorkOrder"
    ElseIf cmbparent.text = "S.O." Then
        mPickFrom = "OrdersStk"
        frmpickdata.Tag = "SOrder"
    ElseIf cmbparent.text = "M.R." Then
        mPickFrom = "IndentStk"
        Dim mIndType As String
        mIndType = ""
        If Dir(App.Path + "\TfatIndentPickup.Inf") <> "" Then
            mIndType = ReadFile(App.Path + "\TfatIndentPickup.Inf", "")
            If InStr(mIndType, gType + "-") <> 0 Then
                mIndType = Mid(mIndType, InStr(mIndType, gType))
                mIndType = Mid(mIndType, 1, InStr(mIndType, "^") - 1)
            Else
                mIndType = ""
            End If
        End If
        frmpickdata.Tag = "IndentFetch"
        frmpickdata.mRepStr = "Select I.YearCode,I.Type,I.Prefix,I.Sno,I.Srl,I.Sno,Convert(varchar(10),I.DocDate,103) as [Doc Date]," _
            & "I.Code as [Product COde],M.Name as [Product Name],I.xGrade as Grade,I.xOD as OD,I.xThk as Thickness,I.xLength as Length" _
            & " from IndentStk I " _
            & " Inner Join ItemMaster M on M.Code=I.Code" _
            & " where I.Pending>0 And I.Branch='" + gBranch + "'" _
            & " And I.YearCode+I.Type+I.Prefix+I.Sno+I.Srl Not In (Select Distinct WOParent From WorkOrder) " _
            & "" + IIf(mIndType <> "", " And CharIndex(I.Type,'" + mIndType + "')<>0", "")
    End If
    frmpickdata.Show vbModal
    If frmpickdata.Tag <> "" Then PickParent
    Unload frmpickdata
End Sub

Private Sub txtparent_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtQty_nextsetfocus()
    cmdAccept.SetFocus
End Sub

Public Function PickParent()
    txtParent.text = frmpickdata.Tag
    Unload frmpickdata
    Dim rspick As New ADODB.Recordset
    OpenRsView rspick, mPickFrom, " yearcode+type+prefix+Sno+srl='" + txtParent.text + "'"
    If rspick.EOF = False Then
        TxtWoNumber.text = rspick!Type + "/" + rspick!srl + "/" + Trim(Str(Val(rspick!sno)))
        txtfinishcode.text = rspick!Code
        rsItemCode.MoveFirst
        rsItemCode.Find ("code='" + rspick!Code + "'")
        If rsItemCode.EOF = False Then txtfinishname.text = rsItemCode!Name
        Call allocationf.GetData(rspick!Code)
        Call allocationf.PickDataFromTable(rspick)
        
        If UCase(mPickFrom) = "WORKORDER" Then
            txtParent.text = rspick!Yearcode + rspick!Type + rspick!Prefix + rspick!srl
            lblfinishunit.Caption = rspick!Unit
            Call txtqty.GetData(rspick!Qty)
            'For Suraj
            If gHWSerial = "SPL079" Then
                Call comboboxaddfromdata(cmbfinishunit2, "select unit1code from unitconversion where code='" + txtfinishcode.text + "'", "unit1code")
                'Suraj Stainess Second unit set "Pcs"
                For i = 0 To cmbfinishunit2.ListCount - 1
                    cmbfinishunit2.ListIndex = i
                    If cmbfinishunit2.text = "Pcs" Then Exit For
                Next
                Call allocationf.UnitConvertion(txtfinishcode.text, mType, mprefix, msrl, "00999", txtfinishqty, txtfinishqty2, lblfinishunit.Caption, cmbfinishunit2.text, mTempAlloc, True)
            End If
        Else
            txtParent.text = rspick!Yearcode + rspick!Type + rspick!Prefix + rspick!sno + rspick!srl
            lblfinishunit.Caption = rspick!Unit
            Call txtfinishqty.GetData(rspick!Qty)
            Call comboboxaddfromdata(cmbfinishunit2, "select unit1code from unitconversion where code='" + txtfinishcode.text + "'", "unit1code")
            If gHWSerial = "SPL079" Then
                If Trim(rspick!Unit2) <> "" Then
                    cmbfinishunit2.Visible = True
                    txtfinishconverter.Visible = True
                    txtfinishqty2.Visible = True
                    cmbfinishunit2.text = rspick!Unit2
                    txtfinishqty2.GetData rspick!Qty2
                Else
                    'Suraj Stainess Second unit set "Pcs"
                    For i = 0 To cmbfinishunit2.ListCount - 1
                        cmbfinishunit2.ListIndex = i
                        If cmbfinishunit2.text = "Pcs" Then
                           Exit For
                        End If
                    Next
                    Call allocationf.UnitConvertion(txtfinishcode.text, mType, mprefix, msrl, "00999", txtfinishqty, txtfinishqty2, lblfinishunit.Caption, cmbfinishunit2.text, mTempAlloc, True)
                End If
            End If
        End If
        'txtSrl.text = Right(rspick!Srl, 4) + Right(rspick!Sno, 3)
        txtsrl.text = rspick!srl + Right(rspick!sno, 3)
    End If
    
    If txtfinishcode.text <> "" Then
        Dim rsBom As New ADODB.Recordset
        OpenRsView rsBom, "ItemBom", "Code='" + txtfinishcode.text + "'"
        If rsBom.EOF = False Then
            Dim rsStk As New ADODB.Recordset, mBatchSize As Currency
            OpenRsAdd rsStk, mTempFile, ""
            mSno = "00000"
            rsBom.MoveFirst
            Do While rsBom.EOF = False
                With rsStk
                    mSno = FindSno(mSno)
                    .AddNew
                    NullValueChange rsStk
                    !Yearcode = gYearcode
                    !MainType = "IV"
                    !SubType = "WO"
                    !Type = mType
                    !srl = msrl
                    !Branch = gBranch
                    !sno = mSno
                    !Code = rsBom!BomCode
                    mBatchSize = IIf(rsBom!BatchSize <> 0, rsBom!BatchSize, 1)
                    !Qty = Round((txtfinishqty.text * rsBom!Qty) / mBatchSize, 4)
                    !Qty = Round((txtfinishqty2.text * rsBom!Qty2) / mBatchSize, 4)
                    !Unit = rsBom!Unit
                    !Unit2 = rsBom!Unit2
                    .Update
                End With
                rsBom.MoveNext
            Loop
            rsStk.Close
        End If
        rsBom.Close
        griddataentrysetting "DataEntry - WorkOrder RM", " from " + mTempFile + " as a inner join itemmaster on itemmaster.code=a.code order by sno", gridprod
    End If
End Function

Public Function pickprocess()
    If GridProcess.TextMatrix(1, 1) <> "" Then
        GridProcess.Rows = GridProcess.Rows + 1
        mRow = GridProcess.Rows - 1
    Else
        mRow = 1
    End If
    GridProcess.TextMatrix(mRow, 2) = frmpickdata.mLinkDocno
    GridProcess.TextMatrix(mRow, 1) = mRow
    Unload frmpickdata
End Function

Private Sub prodaddon_addonaccept()
    prodaddon.Visible = False
    Call lockcontroltagwise(frmworkord, True, "PROD")
End Sub

Private Sub prodaddon_addondiscard()
    prodaddon.Visible = False
    Call lockcontroltagwise(frmworkord, True, "PROD")
End Sub

Private Function PrintVoucher(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xdesignname As String)
    Dim mxTop As Integer
    Dim mBodyTop As Integer
    Dim mTopMargin As Integer
    Dim mLeftMargin As Integer
    Dim mBodyBottom As Integer
    Dim rsDocDesign As New ADODB.Recordset
    Dim rsDocDesign1 As New ADODB.Recordset
    Dim mBase1 As String
    Dim mHeader As Currency
    Dim mColHeader As Currency
    Dim mFooter As Currency
    Dim mEnd As Currency
    Dim mtable As String
    Dim mTableStk As String
       
    mtable = "stock"
    mTableStk = "stock"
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
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmp on addonmp.yearcode=stock.yearcode and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".DBO.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".DBO.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmp on addonmp.yearcode=stock.yearcode and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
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
    rsData.Open "select * from stock where yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".DBO.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
            msqlstr = " from stock"
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
            msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
            msqlstr = msqlstr + " where  stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "' order by stock.sno"
            If (mtop + mBodyTop) >= mBodyBottom Then
                MsgBox "Bodybottom"
                rsDocDesign.Close
                rsDocDesign1.Close
                mtop = 0
                'PageBreak
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".DBO.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype,fldtop,fldleft", CnnDatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from stock"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
                msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
                msqlstr = msqlstr + " where  stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "' order by stock.sno"
'                transferintextfile msqlstr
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
    rsDocDesign.Open "select * from " + gnTfatSet + ".DBO.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock" & _
            " inner join itemmaster on itemmaster.code=stock.code" & _
            " LEFT OUTER JOIN " + gnTfatSet + ".DBO.tfatcomp as tfatcomp ON tfatcomp.code='001'" & _
            " left outer join addonmp on addonmp.yearcode=stock.yearcode and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl" & _
            " where stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

Private Function gridheading()
    With GridProcess
        .TextMatrix(0, 1) = "Sno"
        .TextMatrix(0, 2) = "Process"
        .ColWidth(0) = 0
        .ColWidth(1) = 1000
        .ColWidth(2) = 2500
    End With
        
    With GridLot
        .Rows = 2
        .Cols = 4
        .FixedCols = 1
        .TextMatrix(0, 1) = "LotNo"
        .TextMatrix(0, 2) = "(Pcs)"
        .TextMatrix(0, 3) = "(Kgs)"
        .ColWidth(0) = 0
        .ColWidth(1) = 800
        .ColWidth(2) = 1000
        .ColWidth(3) = 1000
    End With
        
    With GridCycle
         .Rows = 2
         .FixedRows = 1
         .Cols = 6
         .TextMatrix(0, 0) = "Process"
         .TextMatrix(0, 1) = "Plug/Mandril"
         .TextMatrix(0, 2) = "DIE"
         .TextMatrix(0, 3) = "OD"
         .TextMatrix(0, 4) = "THK"
         .TextMatrix(0, 5) = "Length"
         .ColWidth(0) = 800
         .ColWidth(1) = 1200
         .ColWidth(2) = 1000
         .ColWidth(3) = 1000
         .ColWidth(4) = 1000
         .ColWidth(5) = 1000
    End With
End Function

Private Function surajdatasave()
    Dim mFinalStore As String
    If cmbFinalStore.text <> "" And mType = "WST" Then mFinalStore = FindValue("select code from stores where name='" + cmbFinalStore.text + "' and branch='" + gBranch + "'")
    OpenRsAdd rsWork, "", "Select * from addonwo where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    If rsWork.EOF = False Then
        With rsWork
            !F001 = txtfinishqty2.text 'Pcs of Pipe
            
            'Coil Detail
            !F002 = txtF002.text 'Total Coil
            !F003 = txtF003.text 'From COil
            !F004 = txtF004.text 'Lot Make
            
            'Lot Detail
            !F005 = txtF005.text 'Lot Qty
            !F006 = txtF006.text 'Total Lot
            !F007 = txtF007.text 'Start Lot No.
            !F008 = txtF008.text 'End Lot No.
            
            'Add For STD Plant
            !F021 = mFinalStore  'Final Stage process of multiple cycle
            !F022 = ""           'Current Process Stage Running
            'No. of Cycle
            Dim mNo As Integer
            Dim mfld As String
            !F026 = txtF026.text 'No. of Cycle
            mNo = 27
            For i = 1 To GridCycle.Rows - 1
                For x = 1 To 5
                    .Fields("F" + IIf(mNo < 100, "0", "") + Trim(Str(mNo))) = GridCycle.TextMatrix(i, x)
                    mNo = mNo + 1
                Next
                For x = 6 To 11
                    .Fields("F" + IIf(mNo < 100, "0", "") + Trim(Str(mNo))) = ""
                    mNo = mNo + 1
                Next
            Next
            .Update
        End With
    End If
    rsWork.Close
        
    'Lot wise Child workorder create
    If GridLot.TextMatrix(1, 1) <> "" Then
        For i = 1 To GridLot.Rows - 1
            OpenRsAdd rsWork, "", "select * from workorder where 1=2"
            With rsWork
                .AddNew
                NullValueChange rsWork
                !Party = mPartyCode
                !Branch = gBranch
                !SubType = "WO"
                !Prefix = mprefix
                !Code = txtfinishcode.text
                !wodate = DateDoc.mDocDate
                !Qty = Val(GridLot.TextMatrix(i, 2))
                !Priority = "Low"
                !TouchValue = mTouchValue
                !AuthIds = gUser
                !zQty = Trim(Str(txtfinishqty.text))
                !Docdate = DateDoc.mDocDate
                !MainType = "IV"
                !Type = mTypeLot
                !srl = Right(msrl, 4) + GridLot.TextMatrix(i, 1)
                !Wono = TxtWoNumber.text
                !WODesc = txtwodescr.text
                !WOParent = gYearcode + mType + mprefix + msrl
                !ReqDate = DateDoc.mDocDate
                !Authorise = "A00"
                !WOAction = "A"
                !Yearcode = gYearcode
                !HWSerial = gHWSerial
                !RevNo = "00001"
                allocationf.SaveData rsWork
                
                !HWSerial2 = gHWSerial2
                !RevDate = DateDoc.mDocDate
                !Pending = txtfinishqty.text
                !DeliveryDate = DateDoc.mDocDate
                !EnteredBy = gUser
                !sno = ""
                .Update
            End With
            rsWork.Close
                
            OpenRsAdd rsWork, "", "select * from addonwo where 1=2"
            With rsWork
                .AddNew
                NullValueChange rsWork
                !Branch = gBranch
                !Yearcode = gYearcode
                !Type = mTypeLot
                !Prefix = mprefix
                !srl = Right(msrl, 4) + GridLot.TextMatrix(i, 1)
                !Docdate = DateDoc.mDocDate
                !AuthIds = gUser
                !Authorise = "A00"
                !HWSerial = gHWSerial
                !HWSerial2 = gHWSerial2
                !EnteredBy = gUser
                !F001 = txtfinishqty2.text
                .Update
            End With
            rsWork.Close
        Next
    End If
End Function

Private Function GetDataEdit()
    OpenRsView rsWork, "WorkOrder", " Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", ""
    If rsWork.EOF = False Then
        mType = rsWork!Type
        mprefix = rsWork!Prefix
        msrl = rsWork!srl
        DateDoc.getdate rsWork!Docdate
        txtsrl.text = rsWork!srl
        txtfinishcode.text = rsWork!Code
        txtfinishname.text = FindValue("select name from itemmaster where code='" + rsWork!Code + "'")
        txtfinishqty.GetData rsWork!Qty
        TxtWoNumber.text = rsWork!Wono
        cmbparent.ListIndex = 0
        txtParent.text = rsWork!WOParent
        Call allocationf.GetData(rsWork!Code)
        Call allocationf.PickDataFromTable(rsWork)
        Call comboboxaddfromdata(cmbfinishunit2, "select unit1code from unitconversion where code='" + txtfinishcode.text + "'", "unit1code")
        If gCompany = "SURAJ" Then
            cmbfinishunit2.Visible = True
            txtfinishconverter.Visible = True
            txtfinishqty2.Visible = True
            'cmbfinishunit2.text = rswork!unit2
            'txtfinishqty2.getdata rswork!qty2
        End If
        
        'Rawmaterial/Labour
        CnnDatabase.Execute "Insert into " + mTempFile + " select * from workorderStk where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        Call griddataentrysetting("DataEntry - WorkOrder RM", " from " + mTempFile + " as a inner join itemmaster on itemmaster.code=a.code order by sno", gridprod)
        
        'Process
        Dim rsproc As New ADODB.Recordset
        OpenRsView rsproc, "WorkOrderProcess", " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mprefix + "' and srl='" + msrl + "' order by sno", ""
        If rsproc.RecordCount > 0 Then
            GridProcess.Rows = 1
            rsproc.MoveFirst
            Do Until rsproc.EOF
                GridProcess.Rows = GridProcess.Rows + 1
                GridProcess.TextMatrix(GridProcess.Rows - 1, 1) = rsproc!sno
                GridProcess.TextMatrix(GridProcess.Rows - 1, 2) = rsproc!Process
                rsproc.MoveNext
            Loop
            If GridProcess.Rows > 1 Then GridProcess.FixedRows = 1
        End If
        rsproc.Close
        
        'AddonWo Edit
        addon.GetDataEdit "WO", gYearcode, gBranch, mType, mprefix, msrl
                
        'Addon Detail of Suraj Stainless
        If gCompany = "SURAJ" Then
            Dim rsAddon As New ADODB.Recordset
            OpenRsView rsAddon, "AddonWo", " YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
            If rsAddon.RecordCount > 0 Then
                txtfinishqty2.GetData rsAddon!F001
                txtF002.GetData rsAddon!F002
                txtF003.GetData rsAddon!F003
                txtF004.GetData rsAddon!F004
                txtF005.GetData rsAddon!F005
                txtF006.GetData rsAddon!F006
                txtF007.GetData rsAddon!F007
                txtF008.GetData rsAddon!F008
                
                'No. of Cycle For STD WOrkOrder
                Dim mNo As Integer
                Dim mfld As String
                txtF026.GetData rsAddon!F026   'No. of Cycle
                GridCycle.Rows = txtF026.text + 1
                mNo = 27
                For i = 1 To GridCycle.Rows - 1
                    For x = 1 To 5
                        GridCycle.TextMatrix(i, x) = rsAddon.Fields("F" + IIf(mNo < 100, "0", "") + Trim(Str(mNo)))
                        mNo = mNo + 1
                    Next
                    mNo = mNo + 6
                Next
            End If
            rsAddon.Close
            
            'With gridlot
            '    Dim mkgs As Currency
            '    If txtfinishqty.text > 0 And txtfinishqty2.text > 0 Then mkgs = Round(txtfinishqty.text / txtfinishqty2.text, 3)
            '    .Rows = 1
            '    For i = txtF007.text To txtF008.text
            '        .Rows = .Rows + 1
            '        mRow = .Rows - 1
            '        .TextMatrix(mRow, 1) = docnofillzero(Trim(Str(i)), 3)
            '        .TextMatrix(mRow, 2) = txtF005.text
            '        .TextMatrix(mRow, 3) = mkgs
            '    Next
            '    If .Rows > 1 Then .FixedRows = 1
            'End With
        End If
    End If
End Function

Private Function BlankForm()
    txtsrl.text = ""
    txtParent.text = ""
    gridheading
End Function


