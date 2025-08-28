VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form frmworkord 
   BackColor       =   &H008AC589&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8910
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13335
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8910
   ScaleWidth      =   13335
   ShowInTaskbar   =   0   'False
   Begin VB.Frame framesuraj 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   7695
      Left            =   15360
      TabIndex        =   59
      Top             =   600
      Visible         =   0   'False
      Width           =   12735
      Begin VB.Frame Frame4 
         BackColor       =   &H00C0C0C0&
         Height          =   735
         Left            =   240
         TabIndex        =   89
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
            TabIndex        =   91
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
            TabIndex        =   90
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
         TabIndex        =   77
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
            TabIndex        =   82
            Top             =   360
            Visible         =   0   'False
            Width           =   1215
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridcycle 
            Height          =   2775
            Left            =   360
            TabIndex        =   80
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
            TabIndex        =   81
            Top             =   360
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   661
         End
         Begin XButtons.XButton cmdcycle1 
            Height          =   315
            Left            =   2520
            TabIndex        =   86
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
            ContainerID     =   986476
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
            TabIndex        =   78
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
         TabIndex        =   68
         Top             =   120
         Visible         =   0   'False
         Width           =   9135
         Begin SSLProd.numtxt txtF008 
            Height          =   315
            Left            =   1320
            TabIndex        =   76
            Top             =   1320
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF007 
            Height          =   315
            Left            =   1320
            TabIndex        =   75
            Top             =   840
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF006 
            Height          =   315
            Left            =   2520
            TabIndex        =   74
            Top             =   360
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF005 
            Height          =   315
            Left            =   960
            TabIndex        =   73
            Top             =   360
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
         End
         Begin XButtons.XButton cmdlot 
            Height          =   435
            Left            =   2040
            TabIndex        =   79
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
            ContainerID     =   3476790
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridlot 
            Height          =   1575
            Left            =   3480
            TabIndex        =   85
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
            TabIndex        =   72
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
            TabIndex        =   71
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
            TabIndex        =   70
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
            TabIndex        =   69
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
         TabIndex        =   60
         Top             =   120
         Visible         =   0   'False
         Width           =   2895
         Begin SSLProd.numtxt txtF004 
            Height          =   315
            Left            =   1320
            TabIndex        =   66
            Top             =   1320
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF003 
            Height          =   315
            Left            =   1320
            TabIndex        =   65
            Top             =   840
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF002 
            Height          =   315
            Left            =   1320
            TabIndex        =   64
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
            TabIndex        =   67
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
            TabIndex        =   63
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
            TabIndex        =   62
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
            TabIndex        =   61
            Top             =   360
            Width           =   1095
         End
      End
      Begin XButtons.XButton cmdsurajaccept 
         Height          =   465
         Left            =   10200
         TabIndex        =   83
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
         ContainerID     =   854132
      End
      Begin XButtons.XButton cmdsurajcancel 
         Height          =   465
         Left            =   11295
         TabIndex        =   84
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
         ContainerID     =   854132
      End
      Begin VB.Shape Shape4 
         Height          =   7695
         Left            =   120
         Top             =   0
         Width           =   12735
      End
   End
   Begin SSLProd.addon prodaddon 
      Height          =   5055
      Left            =   13560
      TabIndex        =   58
      Top             =   4800
      Visible         =   0   'False
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   8916
   End
   Begin SSLProd.addon addon 
      Height          =   5055
      Left            =   16200
      TabIndex        =   57
      Top             =   1680
      Visible         =   0   'False
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   8916
   End
   Begin VB.Frame framefooter 
      BackColor       =   &H008AC589&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   810
      Left            =   10
      TabIndex        =   23
      Top             =   8280
      Width           =   13425
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   9840
         TabIndex        =   25
         Top             =   90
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
         ContainerID     =   9833268
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12045
         TabIndex        =   26
         Top             =   90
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
         ContainerID     =   9833268
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   10920
         TabIndex        =   27
         Top             =   90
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
         ContainerID     =   9833268
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   11040
         TabIndex        =   28
         Top             =   90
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
         ContainerID     =   9833268
      End
      Begin XButtons.XButton cmdaddon 
         Height          =   420
         Left            =   135
         TabIndex        =   24
         Top             =   90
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
         ContainerID     =   9833268
      End
      Begin XButtons.XButton cmdsurajdet 
         Height          =   420
         Left            =   1395
         TabIndex        =   55
         Top             =   90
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
         ContainerID     =   9833268
      End
      Begin XButtons.XButton CmdAuthorise 
         Height          =   465
         Left            =   7560
         TabIndex        =   130
         Top             =   90
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Authorise"
         Picture         =   "frmworkord.frx":75C8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9833268
      End
      Begin VB.Shape Shape5 
         BackColor       =   &H008AC589&
         Height          =   615
         Left            =   -240
         Top             =   0
         Width           =   13550
      End
   End
   Begin VB.Frame framehead 
      BackColor       =   &H008AC589&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   2175
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   12975
      Begin VB.TextBox txtfinishQty 
         Alignment       =   1  'Right Justify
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
         TabIndex        =   107
         Top             =   840
         Width           =   975
      End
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
         ItemData        =   "frmworkord.frx":7B22
         Left            =   5640
         List            =   "frmworkord.frx":7B35
         Style           =   2  'Dropdown List
         TabIndex        =   56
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
         TabIndex        =   45
         Text            =   "Text5"
         Top             =   450
         Width           =   3735
      End
      Begin SSLProd.allocation allocationf 
         Height          =   2175
         Left            =   10680
         TabIndex        =   22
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
         TabIndex        =   21
         Text            =   "Text4"
         Top             =   0
         Width           =   1335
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
         TabIndex        =   98
         Tag             =   "PROD"
         Top             =   900
         Visible         =   0   'False
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
      End
      Begin VB.Label lbl42 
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
         TabIndex        =   135
         Top             =   1920
         Width           =   1575
      End
      Begin VB.Label lblfinishunit 
         BackStyle       =   0  'Transparent
         Caption         =   "UOM"
         Height          =   255
         Left            =   7080
         TabIndex        =   54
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
   Begin XButtons.XButton cmdexit 
      Height          =   405
      Left            =   12930
      TabIndex        =   44
      Top             =   15
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "frmworkord.frx":7B57
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1706648
   End
   Begin TabDlg.SSTab Cycle 
      Height          =   5460
      Left            =   120
      TabIndex        =   0
      Top             =   2805
      Width           =   13095
      _ExtentX        =   23098
      _ExtentY        =   9631
      _Version        =   393216
      Tabs            =   4
      Tab             =   2
      TabsPerRow      =   4
      TabHeight       =   520
      BackColor       =   9094537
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
      TabPicture(0)   =   "frmworkord.frx":80B1
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "cmdChangeProcess"
      Tab(0).Control(1)=   "GridProcess"
      Tab(0).Control(2)=   "cmdeleteprocess"
      Tab(0).Control(3)=   "cmdaddprocess"
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Material / Labour"
      TabPicture(1)   =   "frmworkord.frx":80CD
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "cmdEditItem"
      Tab(1).Control(1)=   "cmddeleteitem"
      Tab(1).Control(2)=   "cmdadditem"
      Tab(1).Control(3)=   "gridprod"
      Tab(1).Control(4)=   "frameprod"
      Tab(1).ControlCount=   5
      TabCaption(2)   =   "Finish Detail"
      TabPicture(2)   =   "frmworkord.frx":80E9
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "Label27"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).Control(1)=   "Label28"
      Tab(2).Control(1).Enabled=   0   'False
      Tab(2).Control(2)=   "Line2"
      Tab(2).Control(2).Enabled=   0   'False
      Tab(2).Control(3)=   "Label29"
      Tab(2).Control(3).Enabled=   0   'False
      Tab(2).Control(4)=   "Label30"
      Tab(2).Control(4).Enabled=   0   'False
      Tab(2).Control(5)=   "Label31"
      Tab(2).Control(5).Enabled=   0   'False
      Tab(2).Control(6)=   "Label32"
      Tab(2).Control(6).Enabled=   0   'False
      Tab(2).Control(7)=   "Label33"
      Tab(2).Control(7).Enabled=   0   'False
      Tab(2).Control(8)=   "GridFinish"
      Tab(2).Control(8).Enabled=   0   'False
      Tab(2).Control(9)=   "XButton3"
      Tab(2).Control(9).Enabled=   0   'False
      Tab(2).Control(10)=   "XButton2"
      Tab(2).Control(10).Enabled=   0   'False
      Tab(2).Control(11)=   "XButton1"
      Tab(2).Control(11).Enabled=   0   'False
      Tab(2).Control(12)=   "Frame5"
      Tab(2).Control(12).Enabled=   0   'False
      Tab(2).ControlCount=   13
      TabCaption(3)   =   "Process"
      TabPicture(3)   =   "frmworkord.frx":8105
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame6"
      Tab(3).ControlCount=   1
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ClipControls    =   0   'False
         Height          =   4935
         Left            =   -74880
         TabIndex        =   136
         Top             =   360
         Width           =   12855
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F213"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   0
            Left            =   480
            Style           =   2  'Dropdown List
            TabIndex        =   171
            Top             =   480
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F214"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   1
            Left            =   3840
            Style           =   2  'Dropdown List
            TabIndex        =   170
            Top             =   480
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F215"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   2
            Left            =   6960
            Style           =   2  'Dropdown List
            TabIndex        =   169
            Top             =   480
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F216"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   3
            Left            =   10080
            Style           =   2  'Dropdown List
            TabIndex        =   168
            Top             =   480
            Width           =   2415
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F217"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   4
            Left            =   480
            Style           =   2  'Dropdown List
            TabIndex        =   167
            Top             =   960
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F218"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   5
            Left            =   3840
            Style           =   2  'Dropdown List
            TabIndex        =   166
            Top             =   960
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F219"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   6
            Left            =   6960
            Style           =   2  'Dropdown List
            TabIndex        =   165
            Top             =   960
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F220"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   7
            Left            =   10080
            Style           =   2  'Dropdown List
            TabIndex        =   164
            Top             =   960
            Width           =   2415
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F221"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   8
            Left            =   480
            Style           =   2  'Dropdown List
            TabIndex        =   163
            Top             =   1440
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F222"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   9
            Left            =   3840
            Style           =   2  'Dropdown List
            TabIndex        =   162
            Top             =   1440
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F223"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   10
            Left            =   6960
            Style           =   2  'Dropdown List
            TabIndex        =   161
            Top             =   1440
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F224"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   11
            Left            =   10080
            Style           =   2  'Dropdown List
            TabIndex        =   160
            Top             =   1440
            Width           =   2415
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F225"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   12
            Left            =   480
            Style           =   2  'Dropdown List
            TabIndex        =   159
            Top             =   1920
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F226"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   13
            Left            =   3840
            Style           =   2  'Dropdown List
            TabIndex        =   158
            Top             =   1920
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F227"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   14
            Left            =   6960
            Style           =   2  'Dropdown List
            TabIndex        =   157
            Top             =   1920
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F228"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   15
            Left            =   10080
            Style           =   2  'Dropdown List
            TabIndex        =   156
            Top             =   1920
            Width           =   2415
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F229"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   16
            Left            =   480
            Style           =   2  'Dropdown List
            TabIndex        =   155
            Top             =   2400
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F230"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   17
            Left            =   3840
            Style           =   2  'Dropdown List
            TabIndex        =   154
            Top             =   2400
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F231"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   18
            Left            =   6960
            Style           =   2  'Dropdown List
            TabIndex        =   153
            Top             =   2400
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcess 
            DataField       =   "F232"
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Index           =   19
            Left            =   10080
            Style           =   2  'Dropdown List
            TabIndex        =   152
            Top             =   2400
            Width           =   2415
         End
         Begin VB.ComboBox cmbProcessF319 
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
            ItemData        =   "frmworkord.frx":8121
            Left            =   480
            List            =   "frmworkord.frx":8134
            Style           =   2  'Dropdown List
            TabIndex        =   151
            Top             =   2880
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF320 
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
            ItemData        =   "frmworkord.frx":8156
            Left            =   3840
            List            =   "frmworkord.frx":8169
            Style           =   2  'Dropdown List
            TabIndex        =   150
            Top             =   2880
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF321 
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
            ItemData        =   "frmworkord.frx":818B
            Left            =   6960
            List            =   "frmworkord.frx":819E
            Style           =   2  'Dropdown List
            TabIndex        =   149
            Top             =   2880
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF322 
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
            ItemData        =   "frmworkord.frx":81C0
            Left            =   10080
            List            =   "frmworkord.frx":81D3
            Style           =   2  'Dropdown List
            TabIndex        =   148
            Top             =   2880
            Width           =   2415
         End
         Begin VB.ComboBox cmbProcessF323 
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
            ItemData        =   "frmworkord.frx":81F5
            Left            =   480
            List            =   "frmworkord.frx":8208
            Style           =   2  'Dropdown List
            TabIndex        =   147
            Top             =   3360
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF324 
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
            ItemData        =   "frmworkord.frx":822A
            Left            =   3840
            List            =   "frmworkord.frx":823D
            Style           =   2  'Dropdown List
            TabIndex        =   146
            Top             =   3360
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF325 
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
            ItemData        =   "frmworkord.frx":825F
            Left            =   6960
            List            =   "frmworkord.frx":8272
            Style           =   2  'Dropdown List
            TabIndex        =   145
            Top             =   3360
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF326 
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
            ItemData        =   "frmworkord.frx":8294
            Left            =   10080
            List            =   "frmworkord.frx":82A7
            Style           =   2  'Dropdown List
            TabIndex        =   144
            Top             =   3360
            Width           =   2415
         End
         Begin VB.ComboBox cmbProcessF327 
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
            ItemData        =   "frmworkord.frx":82C9
            Left            =   480
            List            =   "frmworkord.frx":82DC
            Style           =   2  'Dropdown List
            TabIndex        =   143
            Top             =   3840
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF328 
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
            ItemData        =   "frmworkord.frx":82FE
            Left            =   3840
            List            =   "frmworkord.frx":8311
            Style           =   2  'Dropdown List
            TabIndex        =   142
            Top             =   3840
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF329 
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
            ItemData        =   "frmworkord.frx":8333
            Left            =   6960
            List            =   "frmworkord.frx":8346
            Style           =   2  'Dropdown List
            TabIndex        =   141
            Top             =   3840
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF330 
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
            ItemData        =   "frmworkord.frx":8368
            Left            =   10080
            List            =   "frmworkord.frx":837B
            Style           =   2  'Dropdown List
            TabIndex        =   140
            Top             =   3840
            Width           =   2415
         End
         Begin VB.ComboBox cmbProcessF331 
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
            ItemData        =   "frmworkord.frx":839D
            Left            =   480
            List            =   "frmworkord.frx":83B0
            Style           =   2  'Dropdown List
            TabIndex        =   139
            Top             =   4320
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF332 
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
            ItemData        =   "frmworkord.frx":83D2
            Left            =   3840
            List            =   "frmworkord.frx":83E5
            Style           =   2  'Dropdown List
            TabIndex        =   138
            Top             =   4320
            Width           =   2775
         End
         Begin VB.ComboBox cmbProcessF333 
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
            ItemData        =   "frmworkord.frx":8407
            Left            =   6960
            List            =   "frmworkord.frx":841A
            Style           =   2  'Dropdown List
            TabIndex        =   137
            Top             =   4320
            Width           =   2775
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   206
            Top             =   480
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            Height          =   255
            Index           =   1
            Left            =   3240
            TabIndex        =   205
            Top             =   480
            Width           =   375
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            Height          =   255
            Index           =   2
            Left            =   6600
            TabIndex        =   204
            Top             =   480
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "4"
            Height          =   255
            Index           =   3
            Left            =   9720
            TabIndex        =   203
            Top             =   480
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "5"
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   202
            Top             =   960
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "6"
            Height          =   255
            Index           =   5
            Left            =   3240
            TabIndex        =   201
            Top             =   960
            Width           =   375
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "7"
            Height          =   255
            Index           =   6
            Left            =   6600
            TabIndex        =   200
            Top             =   960
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "8"
            Height          =   255
            Index           =   7
            Left            =   9720
            TabIndex        =   199
            Top             =   960
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "9"
            Height          =   255
            Index           =   8
            Left            =   120
            TabIndex        =   198
            Top             =   1440
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "10"
            Height          =   255
            Index           =   9
            Left            =   3240
            TabIndex        =   197
            Top             =   1440
            Width           =   375
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "11"
            Height          =   255
            Index           =   10
            Left            =   6600
            TabIndex        =   196
            Top             =   1440
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "12"
            Height          =   255
            Index           =   11
            Left            =   9720
            TabIndex        =   195
            Top             =   1440
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "13"
            Height          =   255
            Index           =   12
            Left            =   120
            TabIndex        =   194
            Top             =   1920
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "14"
            Height          =   255
            Index           =   13
            Left            =   3240
            TabIndex        =   193
            Top             =   1920
            Width           =   375
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "15"
            Height          =   255
            Index           =   14
            Left            =   6600
            TabIndex        =   192
            Top             =   1920
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "16"
            Height          =   255
            Index           =   15
            Left            =   9720
            TabIndex        =   191
            Top             =   1920
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "17"
            Height          =   255
            Index           =   16
            Left            =   120
            TabIndex        =   190
            Top             =   2400
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "18"
            Height          =   255
            Index           =   17
            Left            =   3240
            TabIndex        =   189
            Top             =   2400
            Width           =   375
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "19"
            Height          =   255
            Index           =   18
            Left            =   6600
            TabIndex        =   188
            Top             =   2400
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "20"
            Height          =   255
            Index           =   19
            Left            =   9720
            TabIndex        =   187
            Top             =   2400
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "33"
            Height          =   255
            Index           =   21
            Left            =   120
            TabIndex        =   186
            Top             =   4320
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "29"
            Height          =   255
            Index           =   22
            Left            =   120
            TabIndex        =   185
            Top             =   3840
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "25"
            Height          =   255
            Index           =   24
            Left            =   120
            TabIndex        =   184
            Top             =   3360
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "21"
            Height          =   255
            Index           =   25
            Left            =   120
            TabIndex        =   183
            Top             =   2880
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "35"
            Height          =   255
            Index           =   20
            Left            =   6600
            TabIndex        =   182
            Top             =   4320
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "34"
            Height          =   255
            Index           =   26
            Left            =   3240
            TabIndex        =   181
            Top             =   4320
            Width           =   375
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "32"
            Height          =   255
            Index           =   27
            Left            =   9720
            TabIndex        =   180
            Top             =   3840
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "31"
            Height          =   255
            Index           =   28
            Left            =   6600
            TabIndex        =   179
            Top             =   3840
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "30"
            Height          =   255
            Index           =   29
            Left            =   3240
            TabIndex        =   178
            Top             =   3840
            Width           =   375
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "28"
            Height          =   255
            Index           =   30
            Left            =   9720
            TabIndex        =   177
            Top             =   3360
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "27"
            Height          =   255
            Index           =   31
            Left            =   6600
            TabIndex        =   176
            Top             =   3360
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "26"
            Height          =   255
            Index           =   32
            Left            =   3240
            TabIndex        =   175
            Top             =   3360
            Width           =   375
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "23"
            Height          =   255
            Index           =   33
            Left            =   6600
            TabIndex        =   174
            Top             =   2880
            Width           =   255
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "22"
            Height          =   255
            Index           =   34
            Left            =   3240
            TabIndex        =   173
            Top             =   2880
            Width           =   375
         End
         Begin VB.Label lblProcessCycleNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "24"
            Height          =   255
            Index           =   35
            Left            =   9720
            TabIndex        =   172
            Top             =   2880
            Width           =   255
         End
      End
      Begin VB.Frame Frame5 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   4215
         Left            =   2640
         TabIndex        =   110
         Top             =   480
         Visible         =   0   'False
         Width           =   9015
         Begin VB.TextBox txtNarr 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1095
            Left            =   1320
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   128
            Top             =   2160
            Width           =   7455
         End
         Begin VB.TextBox txtSno 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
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
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   113
            Tag             =   "PROD"
            Top             =   240
            Width           =   975
         End
         Begin VB.ComboBox CmbItemName 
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
            Left            =   1320
            TabIndex        =   112
            Tag             =   "PROD"
            Top             =   1200
            Width           =   4455
         End
         Begin VB.ComboBox CmbItemCode 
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
            Left            =   1320
            TabIndex        =   111
            Tag             =   "PROD"
            Top             =   720
            Width           =   1695
         End
         Begin SSLProd.allocation allocation 
            Height          =   1695
            Left            =   6000
            TabIndex        =   114
            Tag             =   "PROD"
            Top             =   240
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   2990
         End
         Begin XButtons.XButton CmdAccept 
            Height          =   525
            Left            =   6720
            TabIndex        =   115
            Tag             =   "PROD"
            Top             =   3600
            Width           =   1110
            _ExtentX        =   1958
            _ExtentY        =   926
            ForeColor       =   0
            Caption         =   "&Accept"
            Picture         =   "frmworkord.frx":843C
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   4851376
         End
         Begin XButtons.XButton cmdDiscard 
            Height          =   525
            Left            =   7815
            TabIndex        =   116
            Tag             =   "PROD"
            Top             =   3600
            Width           =   1110
            _ExtentX        =   1958
            _ExtentY        =   926
            ForeColor       =   0
            Caption         =   "&Cancel"
            Picture         =   "frmworkord.frx":880E
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   4851376
         End
         Begin SSLProd.numtxt txtQty 
            Height          =   315
            Left            =   1320
            TabIndex        =   117
            Tag             =   "PROD"
            Top             =   1680
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
         End
         Begin XButtons.XButton XButton7 
            Height          =   525
            Left            =   120
            TabIndex        =   118
            Tag             =   "PROD"
            Top             =   3600
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   926
            ForeColor       =   0
            Caption         =   "&Product Addon"
            Picture         =   "frmworkord.frx":8D68
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   4851376
         End
         Begin SSLProd.numtxt txtQty2 
            Height          =   315
            Left            =   4440
            TabIndex        =   119
            Tag             =   "PROD"
            Top             =   1680
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
         End
         Begin XButtons.XButton CmdRMProcess 
            Height          =   525
            Left            =   5520
            TabIndex        =   127
            Tag             =   "PROD"
            Top             =   3600
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   926
            ForeColor       =   0
            Caption         =   "&New Process"
            Picture         =   "frmworkord.frx":B902
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   4851376
         End
         Begin VB.Label Label41 
            BackStyle       =   0  'Transparent
            Caption         =   "Parent Sno : "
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
            Left            =   3120
            TabIndex        =   132
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label LblPSno 
            BackStyle       =   0  'Transparent
            Caption         =   ". "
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
            Left            =   4560
            TabIndex        =   131
            Top             =   240
            Width           =   1215
         End
         Begin VB.Shape Shape3 
            Height          =   4215
            Left            =   0
            Top             =   0
            Width           =   9015
         End
         Begin VB.Label LblUnit 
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
            Left            =   3120
            TabIndex        =   129
            Top             =   720
            Width           =   1215
         End
         Begin VB.Label Label34 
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
            Left            =   240
            TabIndex        =   125
            Top             =   1200
            Width           =   1335
         End
         Begin VB.Label Label35 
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
            Left            =   240
            TabIndex        =   124
            Top             =   720
            Width           =   1215
         End
         Begin VB.Label Label36 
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
            Left            =   240
            TabIndex        =   123
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label37 
            BackStyle       =   0  'Transparent
            Caption         =   "2nd Qty. (Pcs.)"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   3240
            TabIndex        =   122
            Top             =   1680
            Width           =   1095
         End
         Begin VB.Label Label38 
            BackStyle       =   0  'Transparent
            Caption         =   "Qty."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   121
            Top             =   1680
            Width           =   1095
         End
         Begin VB.Label Label39 
            BackStyle       =   0  'Transparent
            Caption         =   "Remarks"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   120
            Top             =   2160
            Width           =   1095
         End
         Begin VB.Line Line3 
            X1              =   0
            X2              =   9000
            Y1              =   3480
            Y2              =   3480
         End
      End
      Begin VB.Frame frameprod 
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   4215
         Left            =   -73320
         TabIndex        =   34
         Tag             =   "PROD"
         Top             =   600
         Visible         =   0   'False
         Width           =   9135
         Begin VB.TextBox TxtNarrRM 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Trebuchet MS"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   975
            Left            =   1440
            MultiLine       =   -1  'True
            TabIndex        =   109
            Text            =   "frmworkord.frx":E49C
            Top             =   2400
            Width           =   5655
         End
         Begin VB.TextBox txtsnoRM 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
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
            Locked          =   -1  'True
            TabIndex        =   46
            Tag             =   "PROD"
            Top             =   360
            Width           =   975
         End
         Begin VB.ComboBox cmbitemnameRM 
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
            Top             =   1320
            Width           =   4455
         End
         Begin VB.ComboBox cmbitemcodeRm 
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
            TabIndex        =   42
            Tag             =   "PROD"
            Top             =   840
            Width           =   1695
         End
         Begin SSLProd.allocation allocationRM 
            Height          =   1575
            Left            =   6120
            TabIndex        =   41
            Tag             =   "PROD"
            Top             =   720
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   3413
         End
         Begin XButtons.XButton cmdAcceptRM 
            Height          =   435
            Left            =   6720
            TabIndex        =   35
            Tag             =   "PROD"
            Top             =   3600
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   767
            ForeColor       =   0
            Caption         =   "&Accept"
            Picture         =   "frmworkord.frx":E4A2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   3737606
         End
         Begin XButtons.XButton cmdDiscardRM 
            Height          =   435
            Left            =   7935
            TabIndex        =   36
            Tag             =   "PROD"
            Top             =   3600
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   767
            ForeColor       =   0
            Caption         =   "&Cancel"
            Picture         =   "frmworkord.frx":E874
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   3737606
         End
         Begin SSLProd.numtxt txtqtyRM 
            Height          =   315
            Left            =   1440
            TabIndex        =   47
            Tag             =   "PROD"
            Top             =   1800
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
         End
         Begin XButtons.XButton XButton4RM 
            Height          =   435
            Left            =   240
            TabIndex        =   50
            Tag             =   "PROD"
            Top             =   3600
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   767
            ForeColor       =   0
            Caption         =   "&Product Addon"
            Picture         =   "frmworkord.frx":EDCE
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   3737606
         End
         Begin SSLProd.numtxt txtQty2Rm 
            Height          =   315
            Left            =   4560
            TabIndex        =   48
            Tag             =   "PROD"
            Top             =   1800
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
         End
         Begin XButtons.XButton xb 
            Height          =   435
            Left            =   1680
            TabIndex        =   126
            Top             =   3600
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   767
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
            ContainerID     =   3737606
         End
         Begin VB.Label LblPSnoRM 
            BackStyle       =   0  'Transparent
            Caption         =   ". "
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
            Left            =   4560
            TabIndex        =   134
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label Label42 
            BackStyle       =   0  'Transparent
            Caption         =   "Parent Sno : "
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
            TabIndex        =   133
            Top             =   360
            Width           =   1215
         End
         Begin VB.Shape Shape2 
            Height          =   4215
            Left            =   0
            Top             =   0
            Width           =   9135
         End
         Begin VB.Label Label40 
            BackStyle       =   0  'Transparent
            Caption         =   "Remarks"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            TabIndex        =   108
            Top             =   2400
            Width           =   1095
         End
         Begin VB.Label Label26 
            BackStyle       =   0  'Transparent
            Caption         =   "2nd Qty. (Pcs.)"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   3360
            TabIndex        =   92
            Top             =   1800
            Width           =   1095
         End
         Begin VB.Label lblunitRM 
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
            X1              =   0
            X2              =   9120
            Y1              =   3480
            Y2              =   3480
         End
         Begin VB.Label Label17 
            BackStyle       =   0  'Transparent
            Caption         =   "Qty. (Kgs.)"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   360
            TabIndex        =   49
            Top             =   1800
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
            TabIndex        =   40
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
            TabIndex        =   39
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
            TabIndex        =   38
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
            TabIndex        =   37
            Top             =   360
            Width           =   1215
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridprod 
         Height          =   4455
         Left            =   -74760
         TabIndex        =   29
         Top             =   480
         Width           =   12735
         _ExtentX        =   22463
         _ExtentY        =   7858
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
         Left            =   -74760
         TabIndex        =   30
         Top             =   5040
         Width           =   945
         _ExtentX        =   1667
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Add New"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2034118
      End
      Begin XButtons.XButton cmddeleteitem 
         Height          =   315
         Left            =   -72960
         TabIndex        =   31
         Top             =   5040
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Delete"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2034118
      End
      Begin XButtons.XButton cmdaddprocess 
         Height          =   315
         Left            =   -74760
         TabIndex        =   32
         Top             =   5040
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&New Process"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2034118
      End
      Begin XButtons.XButton cmdeleteprocess 
         Height          =   315
         Left            =   -72120
         TabIndex        =   33
         Top             =   5040
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Delete Process"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2034118
      End
      Begin XButtons.XButton cmdEditItem 
         Height          =   315
         Left            =   -73800
         TabIndex        =   88
         Top             =   5040
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Edit"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2034118
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridProcess 
         Height          =   4455
         Left            =   -74760
         TabIndex        =   93
         Top             =   480
         Width           =   12615
         _ExtentX        =   22251
         _ExtentY        =   7858
         _Version        =   393216
         Cols            =   13
         FixedCols       =   0
         RowHeightMin    =   350
         BackColorFixed  =   14737632
         BackColorBkg    =   16777215
         WordWrap        =   -1  'True
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   $"frmworkord.frx":11968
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
         _Band(0).Cols   =   13
      End
      Begin XButtons.XButton cmdChangeProcess 
         Height          =   315
         Left            =   -73560
         TabIndex        =   94
         Top             =   5040
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Change Process"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2034118
      End
      Begin XButtons.XButton XButton1 
         Height          =   315
         Left            =   240
         TabIndex        =   95
         Top             =   4980
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Add New"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2034118
      End
      Begin XButtons.XButton XButton2 
         Height          =   315
         Left            =   1920
         TabIndex        =   96
         Top             =   4980
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Delete"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2034118
      End
      Begin XButtons.XButton XButton3 
         Height          =   315
         Left            =   1080
         TabIndex        =   97
         Top             =   4980
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   556
         ForeColor       =   0
         Caption         =   "&Edit"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2034118
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridFinish 
         Height          =   4335
         Left            =   240
         TabIndex        =   106
         Top             =   480
         Width           =   12735
         _ExtentX        =   22463
         _ExtentY        =   7646
         _Version        =   393216
         BackColor       =   16777215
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
      Begin VB.Label Label33 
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
         Left            =   1440
         TabIndex        =   105
         Top             =   2760
         Width           =   1335
      End
      Begin VB.Label Label32 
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
         Left            =   1440
         TabIndex        =   104
         Top             =   1800
         Width           =   1215
      End
      Begin VB.Label Label31 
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
         Left            =   1440
         TabIndex        =   103
         Top             =   2280
         Width           =   1215
      End
      Begin VB.Label Label30 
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
         Left            =   7200
         TabIndex        =   102
         Top             =   1800
         Width           =   1335
      End
      Begin VB.Label Label29 
         BackStyle       =   0  'Transparent
         Caption         =   "Qty."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1440
         TabIndex        =   101
         Top             =   3360
         Width           =   1095
      End
      Begin VB.Line Line2 
         X1              =   1200
         X2              =   10200
         Y1              =   3960
         Y2              =   3960
      End
      Begin VB.Label Label28 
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
         Left            =   4320
         TabIndex        =   100
         Top             =   2280
         Width           =   1215
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "2nd Qty. (Pcs.)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4440
         TabIndex        =   99
         Top             =   3360
         Width           =   1095
      End
   End
   Begin VB.Shape shapeform 
      BackColor       =   &H008AC589&
      Height          =   13935
      Left            =   0
      Top             =   -600
      Width           =   13335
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
      TabIndex        =   87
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
      Top             =   0
      Width           =   13575
   End
End
Attribute VB_Name = "frmworkord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim msqlstr As String, mSno As String, Psno As String
    Dim rsWork As New ADODB.Recordset, rsItemCode As New ADODB.Recordset
    Dim rsItemName As New ADODB.Recordset, rsAllocation As New ADODB.Recordset
    Dim rsAddon As New ADODB.Recordset
    Dim entrymodep As String, mPartycode As String, mTouchValue As String
    Dim mRow As Integer, mRowSel As Integer, mColSel As Integer
    Dim mEntryType As String, mvauto As Boolean
    Public mPSNo As String
    Public Entrymode As String, mYearCode As String, mtype As String
    Public mprefix As String, msrl As String, mTypeLot As String
    Dim i As Integer, x As Integer, mx As Integer
    Dim mProcess As String, mMachine As String, mLabour As String
    Public mTempFile As String
    Dim mTempAlloc As String, mTempProc As String, mtempfileRM As String, mTempItemAddon As String
    Dim mPickFrom As String, mWoNo As String, mFormOpen As Boolean
    Public mOrdRitesh As String
Private Function comboboxaddfromdataprocess(msqlstr As String, fldname As String)
    'cmbdata.Clear
    
                cmbProcessF319.Clear
                cmbProcessF320.Clear
                cmbProcessF321.Clear
                cmbProcessF322.Clear
                cmbProcessF323.Clear
                cmbProcessF324.Clear
                cmbProcessF325.Clear
                cmbProcessF326.Clear
                cmbProcessF327.Clear
                cmbProcessF328.Clear
                cmbProcessF329.Clear
                cmbProcessF330.Clear
                cmbProcessF331.Clear
                cmbProcessF332.Clear
                cmbProcessF333.Clear
    
    Dim rscnn As New ADODB.Recordset
    rscnn.CursorLocation = adUseClient
    rscnn.Open msqlstr, CnnDatabase, adOpenKeyset, adLockReadOnly
    If rscnn.EOF = False Then
        rscnn.MoveFirst
        If fldname <> "" Then
            Do Until rscnn.EOF
                cmbProcessF319.AddItem rscnn.Fields(fldname)
                cmbProcessF320.AddItem rscnn.Fields(fldname)
                cmbProcessF321.AddItem rscnn.Fields(fldname)
                cmbProcessF322.AddItem rscnn.Fields(fldname)
                cmbProcessF323.AddItem rscnn.Fields(fldname)
                cmbProcessF324.AddItem rscnn.Fields(fldname)
                cmbProcessF325.AddItem rscnn.Fields(fldname)
                cmbProcessF326.AddItem rscnn.Fields(fldname)
                cmbProcessF327.AddItem rscnn.Fields(fldname)
                cmbProcessF328.AddItem rscnn.Fields(fldname)
                cmbProcessF329.AddItem rscnn.Fields(fldname)
                cmbProcessF330.AddItem rscnn.Fields(fldname)
                cmbProcessF331.AddItem rscnn.Fields(fldname)
                cmbProcessF332.AddItem rscnn.Fields(fldname)
                cmbProcessF333.AddItem rscnn.Fields(fldname)
                rscnn.MoveNext
            Loop
        Else
            Do Until rscnn.EOF
                cmbProcessF319.AddItem rscnn.Fields(fldname)
                cmbProcessF320.AddItem rscnn.Fields(fldname)
                cmbProcessF321.AddItem rscnn.Fields(fldname)
                cmbProcessF322.AddItem rscnn.Fields(fldname)
                cmbProcessF323.AddItem rscnn.Fields(fldname)
                cmbProcessF324.AddItem rscnn.Fields(fldname)
                cmbProcessF325.AddItem rscnn.Fields(fldname)
                cmbProcessF326.AddItem rscnn.Fields(fldname)
                cmbProcessF327.AddItem rscnn.Fields(fldname)
                cmbProcessF328.AddItem rscnn.Fields(fldname)
                cmbProcessF329.AddItem rscnn.Fields(fldname)
                cmbProcessF330.AddItem rscnn.Fields(fldname)
                cmbProcessF331.AddItem rscnn.Fields(fldname)
                cmbProcessF332.AddItem rscnn.Fields(fldname)
                cmbProcessF333.AddItem rscnn.Fields(fldname)
                rscnn.MoveNext
            Loop
        End If
    End If
    rscnn.Close
End Function


Private Sub addon_addonaccept()
    addon.Visible = False
End Sub

Private Sub cmbitemcodeRm_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If cmbitemname.text = "S.S Flange" Then
            Call allocationRM.GetData(cmbitemcodeRm.text)
        Else
            Call allocationRM.GetData(cmbitemcodeRm.text)
        End If
    End If
End Sub

Private Sub cmdAcceptRM_Click()
    If cmbitemcodeRm.text = "" Then
        cmbitemcodeRm.SetFocus
        Exit Sub
    End If
    If cmbitemnameRM.text = "" Then
        cmbitemname.SetFocus
        Exit Sub
    End If
    If txtqtyRM.text = 0 Then
        txtqtyRM.SetFocus
        Exit Sub
    End If
    If lblunit.Caption = "" Then
        MsgBox "Dear User, Please check product unit not found", vbOKOnly + vbInformation
        Exit Sub
    End If
     If FindValue("Select isnull(Sno,'')  From " + FrmItemAddon.mtempaddon + " Where Sno='" + txtsnoRM.text + "'") = "" And lbl42.Caption = "42" Then
        MsgBox "Dear User, Product Addon Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
    End If
    allocation.CheckBlankGrid
    If allocationRM.mblankgrid = True Then
        MsgBox "Dear User, Allocation not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim rsStock As New ADODB.Recordset
    
    Dim mTolRance As String
    Dim mOAqty As Double, mOAqty2 As Double
        mOAqty = Val(FindValue("Select Sum(Isnull(Qty,0)) From " + mTempFile + " Where Sno ='" + txtsnoRM.text + "'"))
        mOAqty2 = Val(FindValue("Select Sum(Isnull(Qty2,0)) From " + mTempFile + " Where Sno ='" + txtsnoRM.text + "'"))

        If Dir(App.Path + "\OATolerance.Inf") <> "" Then
            'Dim mTolRance As String
            mTolRance = Val(FindValue("Select Sum(Isnull(ordtolerance,0)) From ItemMaster Where Code ='" + cmbitemcodeRm.text + "'"))
        Else
            mTolRance = 0
        End If

        If Val(mTolRance) <> 0 Then mTolRance = Val(mOAqty * mTolRance) / 100


        If Dir(App.Path + "\OATolerance.Inf") <> "" Then
            'Dim mTolRance As String
            mTolRance = Val(FindValue("Select Sum(Isnull(ordtolerance,0)) From ItemMaster Where Code ='" + cmbitemcode.text + "'"))
        Else
            mTolRance = 0
        End If

'        If Val(txtqtyRM.text) > mOAqty + Val(mTolRance) Then
'            MsgBox "Dear " + gUser + ", Workorder RM Qty not allowed more than order Qty", vbOKOnly + vbInformation
'            Exit Sub
'        End If
        
        If Dir(App.Path + "\OATolerance.Inf") <> "" Then
            'Dim mTolRance As String
            mTolRance = Val(FindValue("Select Sum(Isnull(ordtolerance,0)) From ItemMaster Where Code ='" + cmbitemcode.text + "'"))
        Else
            mTolRance = 0
        End If

'        If mOAqty2 <> 0 Then
'            If Val(mTolRance) <> 0 Then mTolRance = Val(mOAqty2 * mTolRance) / 100
'            If Val(txtQty2Rm.text) > mOAqty2 + Val(mTolRance) Then
'                MsgBox "Dear " + gUser + ", Workorder RM Qty 2 not allowed more than order Qty 2", vbOKOnly + vbInformation
'                Exit Sub
'            End If
'        End If
        
    If UCase(entrymodep) = "ADD" Then
        rsStock.CursorLocation = adUseClient
        rsStock.Open "Select * from " + mtempfileRM + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        rsStock.AddNew
    Else
        rsStock.CursorLocation = adUseClient
        rsStock.Open "Select * from " + mtempfileRM + " where sno='" + txtsnoRM.text + "'", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
        If rsStock.EOF = True Then
            rsStock.Close
            rsStock.CursorLocation = adUseClient
            rsStock.Open "Select * from " + mtempfileRM + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            rsStock.AddNew
        End If
    End If
    With rsStock
        Call NullValueChange(rsStock)
        !YearCode = gYearcode
        !MainType = "IV"
        !SubType = "WO"
        !Type = mtype
        !srl = msrl
        !Branch = gBranch
        !Sno = txtsnoRM.text
        !Code = cmbitemcodeRm.text
        !Qty = txtqtyRM.text
        !Qty2 = txtQty2Rm.text
        !Pending2 = !Qty2
        !Unit2 = "Pcs"
        !StockType = 1
        !Narr = TxtNarrRM.text
        !processcode = LblPSnoRM.Caption
        Dim mRsAddon As New ADODB.Recordset
        Dim mF040 As String, mF041  As String
        Dim mF042 As String, mF043 As String, mF049 As String, mF050 As String
        mRsAddon.Open "Select * From " + FrmItemAddon.mtempaddon + " Where Sno ='" + txtsnoRM.text + "'", CnnDatabase, adOpenStatic, adLockReadOnly
        If mRsAddon.EOF <> True Then
             'PQty,Dim1,Dim2,Dim3,ProcessType,Wastage,
             rsStock!PQty = mRsAddon!F040
             rsStock!Dim1 = mRsAddon!F041
             rsStock!Dim2 = mRsAddon!F042
             rsStock!Dim3 = mRsAddon!F043
             rsStock!ProcessType = mRsAddon!F049
             rsStock!Wastage = mRsAddon!F050
        End If
        mRsAddon.Close
        
        rsItemCode.MoveFirst
        rsItemCode.Find ("code='" + cmbitemcodeRm.text + "'")
        If rsItemCode.EOF = False Then !unit = rsItemCode!unit
        Call allocationRM.SaveData(rsStock)
        .Update
        Call prodaddon.TempSaveData("IM", "WO", mtype, mprefix, msrl, txtsnoRM.text, cmbitemcodeRm.text)
    End With
    rsStock.Close
    Call griddataentrysetting("DataEntry - WorkOrder RM", " from " + mtempfileRM + " as a inner join itemmaster on itemmaster.code=a.code order by sno", gridprod)
    frameprod.Visible = False
    Call lockcontroltagwise(frmworkord, True, "")
End Sub

Private Sub cmdadditem_Click()
    entrymodep = "Add"
    lockcontroltagwise frmworkord, False, ""
    frameprod.Visible = True
    txtsno.text = FindSno(gridprod.TextMatrix(gridprod.Rows - 1, 1))
    'cmbitemcode.text = ""
    'cmbitemname.text = ""
    txtqty.GetData 0
    txtqty2.GetData 0
End Sub
Private Sub cmdAddon_Click()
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
    'Load FrmMachinePlan
    With FrmMachinePlan
        .txtDely = ""
        .cmbMachine.ListIndex = -1
        .cmbProcess.ListIndex = -1
        .cmbStore.ListIndex = -1
        .txtTargetDate.Value = Date
        .txtQtyEqsn.text = ""
        .cmbPQty.ListIndex = -1
        .lblProcess.Visible = False: .cmbPQty.Visible = False
        .Show vbModal
        If .Tag <> "" Then
            'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark|Pro No.|Qty
            If GridProcess.Rows = 2 Then If GridProcess.TextMatrix(1, 1) = "" Then GridProcess.Rows = 1
            Dim mPSNo As String
            mPSNo = FindSnoNew(GridProcess.TextMatrix(GridProcess.Rows - 1, 1))
            GridProcess.AddItem CStr(mPSNo) + vbTab _
                & .cmbProcess.text + vbTab _
                & .cmbProcess.text + vbTab _
                & FindValue("Select IsNull(Code,'') from Stores where Name='" + .cmbStore.text + "' And Branch='" + gBranch + "'") + vbTab _
                & .cmbStore.text + vbTab _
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
'End Sub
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

Private Sub CmdAuthorise_Click()
        CnnDatabase.Execute "Update WorkOrder set Authorise = 'A00'  Where Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        CnnDatabase.Execute "Update WorkOrderstk set Authorise = 'A00'  Where Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        CnnDatabase.Execute "Update WorkOrderProcess set Authorise = 'A00'  Where Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        CnnDatabase.Execute "Update AddonWO set Authorise = 'A00'  Where Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        CnnDatabase.Execute "Update Addon@D set Authorise = 'A00'  Where Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        cmdExit_Click
End Sub

Private Sub cmdcancel_Click()
    CnnDatabase.Execute "dELETE FROM  " + mTempFile + ""
    CnnDatabase.Execute "dELETE FROM  " + mtempfileRM + ""
    CnnDatabase.Execute "dELETE FROM  " + mTempAlloc + ""
    'prodaddon.deletetempfile
    Call griddataentrysetting("DataEntry - WorkOrder RM", " from " + mtempfileRM + " as a inner join itemmaster on itemmaster.code=a.code order by sno", gridprod)
    Call griddataentrysetting("DataEntry - WorkOrder Finish", " from " + mTempFile + " as a inner join itemmaster on itemmaster.code=a.code order by sno", GridFinish)
End Sub

Private Sub cmdChangeProcess_Click()
    mRow = GridProcess.RowSel
    If mRow = 0 Then Exit Sub
    
    With FrmMachinePlan
        ComboDataSelect .cmbProcess, GridProcess.TextMatrix(mRow, 2)
        ComboDataSelect .cmbMachine, GridProcess.TextMatrix(mRow, 6)
        ComboDataSelect .cmbStore, GridProcess.TextMatrix(mRow, 4)
        .txtTargetDate.Value = GridProcess.TextMatrix(mRow, 7)
        .txtQtyEqsn.text = GridProcess.TextMatrix(mRow, 9)
        .txtDely.text = GridProcess.TextMatrix(mRow, 8)
        ComboDataSelect .cmbPQty, GridProcess.TextMatrix(mRow, 10)
        .txtqty.text = Val(GridProcess.TextMatrix(mRow, 11))
        .lblProcess.Visible = False: .cmbPQty.Visible = False
        
        If GridProcess.TextMatrix(mRow, 6) = "" Then .cmbMachine.ListIndex = -1
        If GridProcess.TextMatrix(mRow, 4) = "" Then .cmbStore.ListIndex = -1
        
        .Show vbModal
        If .Tag <> "" Then
            GridProcess.TextMatrix(mRow, 1) = .cmbProcess.text
            GridProcess.TextMatrix(mRow, 2) = .cmbProcess.text
            GridProcess.TextMatrix(mRow, 3) = FindValue("Select IsNull(Code,'') from Stores where Name='" + .cmbStore.text + "' And Branch='" + gBranch + "'")
            GridProcess.TextMatrix(mRow, 4) = .cmbStore.text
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

Private Sub cmdDiscardRM_Click()
    frameprod.Visible = False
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

Private Sub CmdRMProcess_Click()
        
        With FrmMachinePlan
                .txtDely = ""
                .cmbMachine.ListIndex = -1
                .cmbProcess.ListIndex = -1
                .cmbStore.ListIndex = -1
                .txtTargetDate.Value = Date
                .txtQtyEqsn.text = ""
                .cmbPQty.ListIndex = -1
                .lblProcess.Visible = False: .cmbPQty.Visible = False
                FrmMachinePlan.Enabled = True
                .Show vbModal
                Dim mGridSno As String
                If .Tag <> "" Then
                    'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark|Pro No.|Qty
                    If GridProcess.Rows = 2 Then If GridProcess.TextMatrix(1, 1) = "" Then GridProcess.Rows = 1
                    'msno = GridProcess.Rows
                    'If GridProcess.Rows = 1 Then
                     mPSNo = CStr(txtsno.text)
                     mGridSno = CStr(GridProcess.Rows)
                     GridProcess.AddItem CStr(mPSNo) + vbTab _
                        & CStr(mGridSno) + vbTab _
                        & .cmbProcess.text + vbTab _
                        & FindValue("Select IsNull(Code,'') from Stores where Name='" + .cmbStore.text + "' And Branch='" + gBranch + "'") + vbTab _
                        & .cmbStore.text + vbTab _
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

Private Sub cmdsurajaccept_Click()
    If mtype = "WST" And cmbFinalStore.ListIndex = -1 Then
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

Private Sub datedoc_nextsetfocus()
    cmbparent.SetFocus
End Sub

Private Sub Form_Load()

    frmmain.MousePointer = vbHourglass
    formcenter frmworkord
    DateDoc.getdate Date
    DateDoc.periodcheck = ""
    mtype = gType
    mYearCode = gYearcode
    Entrymode = gEntrymode
    
    If UCase(gEntrymode) <> "ADD" Then
        msrl = gSrl
        mprefix = gPrefix
        mYearCode = gYearcode
    End If
    
    Call comboboxaddfromdata(cmbitemcode, "select code from itemmaster where flag='L' order by code", "code")
    Call comboboxaddfromdata(cmbitemname, "select name from itemmaster where flag='L' order by name", "name")
    'Call comboboxaddfromdata(cmbFinalStore, "select name from stores where branch='" + gBranch + "'", "name")
    
    Call txtboxtextblank(frmworkord)
    Call griddataentryheadingset("DataEntry - MFG Process", gridprod)
    
    Call addon.variabledefine(gYearcode, "WO", mtype, mprefix, msrl)
    Call prodaddon.variabledefine(gYearcode, "@D", mtype, mprefix, msrl)
    Call addon.GetData("WO", mtype)
    Call prodaddon.GetData("WO", mtype)
    
    rsItemCode.CursorLocation = adUseClient
    rsItemCode.Open "select code,grp,name,unit,cansale,canpurch,CanMfg,QAReqd from itemmaster order by code", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    rsItemName.CursorLocation = adUseClient
    rsItemName.Open "select code,grp,name,unit,cansale,canpurch,CanMfg,QAReqd from itemmaster order by name", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'WorkOrder'  And COLUMN_NAME ='Pending2'") = "" Then
        CnnDatabase.Execute "Alter Table WorkOrder Add Pending2 Money"
        CnnDatabase.Execute "Update WorkOrder Set Pending2= 0 "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'WorkOrderstk'  And COLUMN_NAME ='Pending2'") = "" Then
        CnnDatabase.Execute "Alter Table WorkOrderStk Add Pending2 Money"
        CnnDatabase.Execute "Update WorkOrderStk Set Pending2= 0 "
    End If
    
    defvartrtype
    mTempFile = TempFileCreate("Workorder", "")
    mtempfileRM = TempFileCreate("workorderstk", "")
    'CnnDatabase.Execute "Alter Table " + mTempFile + " add QtyNew Varchar(100)"
    For i = 0 To cmbProcess.Count - 1
        comboboxaddfromdata cmbProcess(i), "Select ProcessCode from ProcessMaster order by 1", "ProcessCode"
    Next
    
     comboboxaddfromdataprocess "Select ProcessCode from ProcessMaster order by 1", "ProcessCode"
    
    mTempAlloc = tempfileallocation
    
    mTempProc = TempFileCreate("WorkOrderProcess", "")
    mTempItemAddon = TempFileCreate("Addon@D", "")
    
    Load FrmItemAddon
    FrmItemAddon.mtempaddon = mTempItemAddon
    
    frmmain.MousePointer = vbDefault
    cmbparent.ListIndex = 3
    gridheading
    
    If UCase(Entrymode) <> "ADD" Then GetDataEdit
    If UCase(Entrymode) = "ADD" Then
        lblentrymode.Caption = "Add Mode"
    ElseIf UCase(Entrymode) = "EDIT" Then
        lblentrymode.Caption = "Edit Mode"
    ElseIf UCase(Entrymode) = "DELETE" Then
        lblentrymode.Caption = "Edit Mode"
    Else
        lblentrymode.Caption = "View/Print Mode"
        cmdSave.Enabled = False
    End If
    If gCompany = "SURAJ" Then
        cmdsurajdet.Visible = True
        If mtype = "WRK" Then mTypeLot = "WPL"
        If mtype = "WST" Then mTypeLot = "WSL"
        If mtype = "WMP" Then mTypeLot = "WML"
    End If
    
    defvartrtype
    TxtLastSrl.text = FindValue("Select IsNull(Max(Srl),'') from WorkOrder where branch = '" + gBranch + "' And Type='" + mtype + "'")
    If UCase(gEntrymode) = "ADD" Then CmdAuthorise.Visible = False
    If UCase(gEntrymode) = "EDIT" Then
        If FindValue("Select Isnull(Type,'') From " + gnTfatSet + ".dbo.TfatUserAudit Where Branch='" + gBranch + "' And Type ='" + gType + "' And ids ='" + gUser + "'") <> "" Then
            If FindValue("Select Isnull(Authorise,'') from Workorder Where Branch = '" + gBranch + "' And YearCode= '" + gYearcode + "' And Type ='" + gType + "' And Srl ='" + gSrl + "'") = "A00" Then
                CmdAuthorise.Visible = False
                MsgBox "Already Authorised, Can't Edit", vbOKOnly + vbInformation
            Else
                CmdAuthorise.Visible = True
            End If
            cmdSave.Enabled = False
        Else
            CmdAuthorise.Visible = False
        End If
    End If
    Load FrmMachinePlan
End Sub

Private Sub Form_Activate()
    If mFormOpen = False Then
        DateDoc.datesetfocus
    End If
    mFormOpen = True
    frameprod.Visible = False
End Sub

Private Sub allocation_nextsetfocus()
    txtqty.SetFocus
End Sub

Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        rsItemCode.MoveFirst
        rsItemCode.Find ("code='" & cmbitemcode.text & "'")
        If rsItemCode.EOF = False Then
            If entrymodep = "Add" Then
                cmbitemname.text = rsItemCode.Fields("name")
                lblunit.Caption = rsItemCode.Fields("unit")
                allocation.mAllocationCanEdit = "OD GRADE SPEC NOI THK WFI LENGTH"
                Call allocation.GetData(cmbitemcode.text)
                If InStr(1, cmbitemcode.text, "SSWNF600Lb.6") <> 0 Or cmbitemname.text = "S.S. Forging" Then
                    Dim rspick As New ADODB.Recordset
                    OpenRsView rspick, mPickFrom, " yearcode+type+prefix+srl = '" + txtParent.text + "' And Sno = '" + txtsno.text + "' And Ordersstk.Pending>0  And (Ordersstk.cancflag = 0 And Ordersstk.Closeflag = 0) And Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl not in (Select Distinct WoParent From WorkORder W Where Right(W.Type,1)<>'L')  Order BY Sno"
                    If rspick.EOF <> True Then
                        allocation.PickDataFromTable rspick
                    End If
                    allocation.mAllocationCanEdit = ""
                    txtqty.SetFocus
                Else
                    allocation.GetFirstRow
                End If
                If allocation.mGridRow = 0 Then txtqty.SetFocus
            Else
                cmbitemname.text = rsItemCode.Fields("name")
                lblunit.Caption = rsItemCode.Fields("unit")
                allocation.mAllocationCanEdit = "OD GRADE SPEC NOI THK WFI LENGTH"
                Call allocation.GetData(cmbitemcode.text)
                allocation.GetFirstRow
                If allocation.mGridRow = 0 Then txtqty.SetFocus
            End If
        End If
    End If
End Sub

Private Sub cmbreason_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
    End If
End Sub

Private Sub cmdaccept_Click()
    'mPSNo = ""
    If cmbitemcode.text = "" Then
        cmbitemcode.SetFocus
        Exit Sub
    End If
    If cmbitemname.text = "" Then
        cmbitemname.SetFocus
        Exit Sub
    End If
    'If txtqty.text = 0 Then
    '    txtqty.SetFocus
    '    Exit Sub
    'End If
    If lblunit.Caption = "" Then
        MsgBox "Dear User, Please check product unit not found", vbOKOnly + vbInformation
        Exit Sub
    End If
    allocation.CheckBlankGrid
    If allocation.mblankgrid = True Then
        MsgBox "Dear User, Allocation not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If allocation.mCheckGrade = True Then
        MsgBox "Dear User, Grade not matched", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If FindValue("Select isnull(Sno,'')  From " + FrmItemAddon.mtempaddon + " Where Sno='" + txtsno.text + "'") = "" And lbl42.Caption = "42" Then
        MsgBox "Dear User, Product Addon Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim mTolRance As String
    Dim mOAqty As Double, mOAqty2 As Double
        mOAqty = Val(FindValue("Select Sum(Isnull(Qty,0)) From " + mTempFile + " Where Sno ='" + txtsno.text + "'"))
        mOAqty2 = Val(FindValue("Select Sum(Isnull(Qty2,0)) From " + mTempFile + " Where Sno ='" + txtsno.text + "'"))

        If Dir(App.Path + "\OATolerance.Inf") <> "" Then
            'Dim mTolRance As String
            mTolRance = Val(FindValue("Select Sum(Isnull(ordtolerance,0)) From ItemMaster Where Code ='" + cmbitemcode.text + "'"))
        Else
            mTolRance = 0
        End If

        If Val(mTolRance) <> 0 Then mTolRance = Val(mOAqty * mTolRance) / 100

'        If Val(txtQty.text) > mOAqty + Val(mTolRance) Then
'            MsgBox "Dear " + gUser + ", Workorder RM Qty not allowed more than order Qty", vbOKOnly + vbInformation
'            Exit Sub
'        End If
        
        If Dir(App.Path + "\OATolerance.Inf") <> "" Then
            mTolRance = Val(FindValue("Select Sum(Isnull(ordtolerance,0)) From ItemMaster Where Code ='" + cmbitemcode.text + "'"))
        Else
            mTolRance = 0
        End If
'        If mOAqty2 <> 0 Then
'            If Val(mTolRance) <> 0 Then mTolRance = Val(mOAqty2 * mTolRance) / 100
'            If Val(txtqty2.text) > mOAqty2 + Val(mTolRance) Then
'                MsgBox "Dear " + gUser + ", Workorder RM Qty 2 not allowed more than order Qty 2", vbOKOnly + vbInformation
'                Exit Sub
'            End If
'        End If
    Dim rsStock As New ADODB.Recordset
    If entrymodep = "Add" Then
        rsStock.CursorLocation = adUseClient
        rsStock.Open "select * from " + mtempfileRM + " where 1=2 Order By Sno ", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        rsStock.AddNew
    Else
        rsStock.CursorLocation = adUseClient
        rsStock.Open "select * from " + mtempfileRM + " where sno='" + txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
        If rsStock.EOF = True Then
            rsStock.Close
            rsStock.CursorLocation = adUseClient
            rsStock.Open "select * from " + mtempfileRM + " where 1=2 Order By Sno", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            rsStock.AddNew
        End If
    End If
    With rsStock
        Call NullValueChange(rsStock)
        !YearCode = gYearcode
        !MainType = "IV"
        !SubType = "WO"
        !Type = mtype
        !srl = msrl
        !Branch = gBranch
        !Sno = txtsno.text
        !Code = cmbitemcode.text
        !Qty = txtqty.text
        !Qty2 = txtqty2.text
        !Pending2 = !Qty2
        !Unit2 = "Pcs"
        !Narr = txtNarr.text
        !processcode = LblPSno.Caption
        
        Dim mRsAddon As New ADODB.Recordset
        Dim mF040 As String, mF041  As String
        Dim mF042 As String, mF043 As String, mF049 As String, mF050 As String
        mRsAddon.Open "Select * From " + FrmItemAddon.mtempaddon + " Where Sno ='" + txtsno.text + "'", CnnDatabase, adOpenStatic, adLockReadOnly
        If mRsAddon.EOF <> True Then
             'PQty,Dim1,Dim2,Dim3,ProcessType,Wastage,
             rsStock!PQty = Val(mRsAddon!F040)
             rsStock!Dim1 = Val(mRsAddon!F041)
             rsStock!Dim2 = Val(mRsAddon!F042)
             rsStock!Dim3 = Val(mRsAddon!F043)
             rsStock!ProcessType = Val(mRsAddon!F049)
             rsStock!Wastage = Val(mRsAddon!F050)
        End If
        mRsAddon.Close
        '!StockType = 1
        rsItemCode.MoveFirst
        rsItemCode.Find ("code='" + cmbitemcode.text + "'")
        If rsItemCode.EOF = False Then !unit = rsItemCode!unit
        Call allocation.SaveData(rsStock)
        !Authorise = "N00"
        .Update
        'FrmItemAddon.TempSaveData("IM", "WO", mtype, mprefix, msrl, txtSno.text, CmbItemCode.text)
    End With
    rsStock.Close
    Call griddataentrysetting("DataEntry - WorkOrder RM", " from " + mtempfileRM + " as a inner join itemmaster on itemmaster.code=a.code order by a.processcode,Sno", gridprod)
    Frame5.Visible = False
    Call lockcontroltagwise(frmworkord, True, "")
End Sub

Private Sub cmddiscard_Click()
    Frame5.Visible = False
    Call lockcontroltagwise(frmworkord, True, "")
End Sub

Private Sub cmdExit_Click()
    rsItemCode.Close
    rsItemName.Close
    DeleteData mTempFile, ""
    DeleteData mtempfileRM, ""
    DropTable mTempAlloc
    DeleteData mTempProc, ""
    DeleteData mTempItemAddon, ""
    prodaddon.deletedatafromtmp
    Unload FrmMachinePlan
    Unload FrmItemAddon
    Unload frmworkord
    Unload frmmain
End Sub

Private Sub cmdsave_Click()
    If cmdSave.Caption = "Delete" Then
        Dim LotDone As String, rswork1 As New ADODB.Recordset
        OpenRsView rswork1, "WorkOrder", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and srl='" + msrl + "'", ""
        LotDone = "False"
        If rswork1.EOF <> True Then
            For i = 0 To rswork1.RecordCount - 1
                If FindValue("Select WoParent From WorkOrder Where WoPArent = '" + rswork1!YearCode + rswork1!Type + rswork1!Sno + rswork1!srl + "' And Right(Type,1) = 'L'") <> "" Then
                    LotDone = "True"
                    Exit For
                ElseIf FindValue("Select WoNumber From IndentStk Where WoNumber = '" + rswork1!YearCode + rswork1!Type + rswork1!Prefix + rswork1!Sno + rswork1!srl + "'") <> "" Then
                    LotDone = "True"
                    Exit For
                Else
                    LotDone = "False"
                    rswork1.MoveNext
                End If
            Next
        End If
        rswork1.Close
        If LotDone = "True" Then
            MsgBox "Lot already Generated, Can't delete", vbOKOnly + vbInformation
            Exit Sub
        Else
            DeleteTransaction
            Exit Sub
        End If
    End If
    If txtfinishcode.text = "" Or txtfinishname.text = "" Then
        MsgBox "Dear " + gUser + ", No finish item selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    'If txtfinishqty.text <= 0 Then
    '    MsgBox "Dear " + gUser + ",Finish qty not accepted zero", vbOKOnly + vbInformation
    '    Exit Sub
    'End If
    
    If gCompany = "SURAJ" Then
        If txtParent.text = "" Then
            MsgBox "Dear " + gUser + ", No parent selected", vbOKOnly + vbInformation
            Exit Sub
        End If
        'If txtfinishqty2.text = 0 Then
         '   MsgBox "Dear " + gUser + ", Pcs or Second QTy not entered", vbOKOnly + vbInformation
         '   Exit Sub
        'End If
        'allocationf.CheckBlankGrid
        'If allocationf.mblankgrid = True Then
        '    MsgBox "Dear " + gUser + ", Blank Allocation not accepted", vbInformation + vbInformation
        '    Exit Sub
        'End If
        
        If Val(FindValue("Select Count(*) from " + mtempfileRM)) = 0 Then
            MsgBox "Dear " + gUser + ", Raw Material not added. Can't Accept", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    If UCase(gCompany) = "SURAJ" Then
        If Val(FindValue("Select Count(*) from " + mtempfileRM)) < Val(FindValue("Select Count(*) from " + mTempFile)) Then
            MsgBox "Dear " + gUser + ", Raw Material is pending to add Can't Accept", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    If UCase(gEntrymode) = "ADD" Then
        mYearCode = gYearcode
        mprefix = getprefix("M", DateDoc.mDocDate)
        'Yearcode  ='" + gYearcode + "' And
        txtsrl.text = Val(FindValue("Select IsNull(Max(Srl),'') from WorkOrder Where Branch='" + gBranch + "' and Type='" + gType + "'")) + 1
        If Len(txtsrl.text) < 6 Then txtsrl.text = PAD(txtsrl.text, 6, "0")
        
        Dim mStart As String, mEnd As String
        
        mStart = FindData("DocTypes", "LimitFrom", "Code='" + mtype + "' and Branch='" + gBranch + "'")
        mEnd = FindData("DocTypes", "LimitTo", "Code='" + mtype + "' and Branch='" + gBranch + "'")

        If Val(mStart) > Val(txtsrl.text) Then txtsrl.text = mStart

        'If gCompany <> "SURAJ" Then
        If mvauto = False Then
            txtsrl.text = ""
            With frmdocnoNew
                .mtype = mtype
                .mprefix = mprefix
                .mtable = "Workorder"
                .mDocDate = DateDoc.mDocDate
                .Show vbModal
                If .Tag <> "" Then
                    txtsrl.text = .Tag
                    If Val(mStart) < Val(txtsrl.text) Then txtsrl.text = mStart
                End If
            End With
            Unload frmdocnoNew
        End If
        If txtsrl.text = "" Then
            Exit Sub
        End If
        SaveData
    Else
        SaveData
    End If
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

Private Sub GridProcess_DblClick()
    If UCase(Entrymode) = "PRINT" Then Exit Sub
    'If UCase(Entrymode) = "EDIT" And UCase(gUser) <> "SUPER" Then Exit Sub
    mRow = GridProcess.RowSel
    If mRow = 0 Then Exit Sub
    
    With FrmMachinePlan
        FrmMachinePlan.Enabled = True
        ComboDataSelect .cmbProcess, GridProcess.TextMatrix(mRow, 2)
        ComboDataSelect .cmbMachine, GridProcess.TextMatrix(mRow, 6)
        ComboDataSelect .cmbStore, GridProcess.TextMatrix(mRow, 4)
        .txtTargetDate.Value = GridProcess.TextMatrix(mRow, 7)
        .txtQtyEqsn.text = GridProcess.TextMatrix(mRow, 9)
        .txtDely.text = GridProcess.TextMatrix(mRow, 8)
        ComboDataSelect .cmbPQty, GridProcess.TextMatrix(mRow, 10)
        .txtqty.text = Val(GridProcess.TextMatrix(mRow, 11))
        .lblProcess.Visible = False: .cmbPQty.Visible = False
        
        If GridProcess.TextMatrix(mRow, 6) = "" Then .cmbMachine.ListIndex = -1
        If GridProcess.TextMatrix(mRow, 4) = "" Then .cmbStore.ListIndex = -1
        mSno = GridProcess.TextMatrix(mRow, 1)
        .Show vbModal
        If .Tag <> "" Then
            GridProcess.TextMatrix(mRow, 1) = mSno
            GridProcess.TextMatrix(mRow, 2) = .cmbProcess.text
            GridProcess.TextMatrix(mRow, 3) = FindValue("Select IsNull(Code,'') from Stores where Name='" + .cmbStore.text + "' And Branch='" + gBranch + "'")
            GridProcess.TextMatrix(mRow, 4) = .cmbStore.text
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


Private Sub txtNarr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmdRMProcess.SetFocus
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
    If UCase(gEntrymode) <> "ADD" Then
        DeleteData "WorkOrder", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "WorkOrderStk", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "WorkOrderProcess", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "AddonWO", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "Addon@D", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    End If
    'If gCompany = "SURAJ" Then
    '    DeleteData "WorkOrder", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mTypeLot + "' and left(srl,4)='" + Left(msrl, 4) + "'"
    '    DeleteData "AddonWO", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mTypeLot + "' and left(srl,4)='" + Left(msrl, 4) + "'"
    'End If
    
     If InStr(1, txtParent.text, "'") <> 0 Then
        mPartycode = FindValue("select Party from ordersstk where yearcode+type+prefix+Sno+srl in (" + txtParent.text + ")")
    Else
        mPartycode = FindValue("select Party from workorder where yearcode+type+prefix+sno+Srl='" + txtParent.text + "'")
    End If
    
    'WorkOrder
'    OpenRsAdd rsWork, "", "select * from workorder where 1=2"
'    With rsWork
'        .AddNew
'        NullValueChange rsWork
'        !Party = mPartyCode
'        !Branch = gBranch
'        !SubType = "WO"
'        !Prefix = mprefix
'        !Code = txtfinishcode.text
'        !wodate = datedoc.mDocDate
'        !Qty = txtfinishQty.text
'        !Qty2 = Val(txtfinishqty2.text)
'        !Priority = "Low"
'        !TouchValue = mTouchValue
'        !authids = gUser
'        !zQty = Trim(Str(txtfinishQty.text))
'        !Docdate = datedoc.mDocDate
'        !MainType = "IV"
'        !Type = mtype
'        !srl = msrl
'        !Wono = txtwonumber.text
'        !WODesc = txtwodescr.text
'        !WoParent = txtParent.text
'        !ReqDate = datedoc.mDocDate
'        !authorise = "A00"
'        !WOAction = "A"
'        !YearCode = gYearcode
'        !hwserial = gHWSerial
'        !RevNo = "00001"
'        allocationf.SaveData rsWork
'
'        !hwserial2 = gHWSerial2
'        !RevDate = datedoc.mDocDate
'        !Pending = Qty
'        !DeliveryDate = datedoc.mDocDate
'        !enteredby = gUser
'        !sno = ""
'        .Update
'    End With
'    rsWork.Close
'
'    'WorkOrderStk

    'msrl = FindDocno("select isnull(max(srl),'') as srl from WorkOrder where yearcode='" + mYearCode + "' and type='" + mtype + "'")
    
    msqlstr = "update " + mTempFile + " set  " & _
               "YearCode='" + gYearcode + "',Branch='" + gBranch + "',Maintype='IV',subtype='WO',type='" + mtype + "',prefix='" + mprefix + "',srl='" + msrl + "',Authorise='N00',AuthIds='" + gUser + "'," & _
              "TouchValue=" + Trim(Str(Val(mTouchValue))) + ",HWSerial='" + gHWSerial + "',RevDate='" + mTouchdate1 + "',DocDate='" + Format(DateDoc.mDocDate, "mm/dd/yyyy") + "',DeliveryDate='" + mTouchdate1 + "',Party='" + mPartycode + "',EnteredBy='" + gUser + "'"
    CnnDatabase.Execute msqlstr
    
    msqlstr = "update " + mtempfileRM + " set YearCode='" + gYearcode + "',Branch='" + gBranch + "',Maintype='IV',subtype='WO',type='" + mtype + "',prefix='" + mprefix + "',srl='" + msrl + "',Authorise='N00',AuthIds='" + gUser + "'," & _
              "TouchValue=" + Trim(Str(Val(mTouchValue))) + ",HWSerial='" + gHWSerial + "',CompletedDate='" + mTouchdate1 + "',TargetDate='" + mTouchdate1 + "',RevDate='" + mTouchdate1 + "',DocDate='" + Format(DateDoc.mDocDate, "mm/dd/yyyy") + "',DeliveryDate='" + mTouchdate1 + "',Party='" + mPartycode + "',EnteredBy='" + gUser + "'"
    CnnDatabase.Execute msqlstr
    'Added by Ritesh
    CnnDatabase.Execute "Insert into WorkOrder select * from " + mTempFile
    
    CnnDatabase.Execute "Insert into WorkOrderStk select * from " + mtempfileRM
    
    'WorkorderProcess
    OpenRsAdd rsWork, "", "select * from WorkOrderProcess where 1=2"
    For x = 1 To GridProcess.Rows - 1
        If GridProcess.TextMatrix(x, 2) <> "" Then
            With rsWork
                .AddNew
                NullValueChange rsWork
                rsWork!Authids = gUser
                rsWork!Authorise = "N00"
                rsWork!Branch = gBranch
                rsWork!Code = txtfinishcode.text
                rsWork!Completed = 0
                rsWork!CompletedDate = DateDoc.mDocDate
                rsWork!Docdate = DateDoc.mDocDate
                rsWork!HWserial = gHWSerial
                rsWork!MainType = "IV"
                rsWork!Prefix = mprefix
                rsWork!Process = GridProcess.TextMatrix(x, 2)
                rsWork!ProcessType = FindValue("Select ProcessType from processmaster where processcode='" + GridProcess.TextMatrix(x, 2) + "' and branch='" + gBranch + "'")
                rsWork!RevDate = DateDoc.mDocDate
                rsWork!RevNo = "00001"
                rsWork!Sno = Val(GridProcess.TextMatrix(x, 1))
                rsWork!srl = CStr(msrl) + CStr(GridProcess.TextMatrix(x, 0))
                rsWork!Store = GridProcess.TextMatrix(x, 3)
                rsWork!QtyEqsn = GridProcess.TextMatrix(x, 5)
                rsWork!Dely = Val(GridProcess.TextMatrix(x, 8))
                rsWork!TargetDate = GridProcess.TextMatrix(x, 7)
                rsWork!DeliveryDate = DateAdd("d", rsWork!Dely, rsWork!TargetDate)
                rsWork!Narr = GridProcess.TextMatrix(x, 9)
                rsWork!PQty = Val(GridProcess.TextMatrix(x, 10))
                rsWork!Qty = Val(GridProcess.TextMatrix(x, 11))
                rsWork!SubType = "WO"
                rsWork!TouchValue = mTouchValue
                rsWork!Type = mtype
                rsWork!YearCode = gYearcode
                rsWork!HWserial2 = gHWSerial
                rsWork!EnteredBy = gUser
                rsWork!Authids = gUser
                .Update
            End With
        End If
    Next
    rsWork.Close
    
    'AuditTrail
    OpenRsAdd rsWork, "", "Select * from " + gnTfatSet + ".dbo.AuditTrail where 1=2"
    With rsWork
        .AddNew
        NullValueChange rsWork
        !TouchValue = mTouchValue
        !Ids = gUser
        !EntryDate = mTouchdate
        !Type = mtype
        !Prefix = mprefix
        !srl = msrl
        !Docdate = DateDoc.mDocDate
        !Amt = 0
        !Branch = gBranch
        !CompCode = gCompcode
        !Opmode = Mid(Entrymode, 1, 1)
        !Party = mPartycode
        !OptionName = lblheading.Caption
        !WorkStation = "WORKORD"
        !Authorise = "A00"
        !Authids = gUser
        !HWserial = gHWSerial
        .Update
    End With
    rsWork.Close
    
    'If cmbparent.text = "S.O." Then
    'CnnDatabase.Execute "Update ordersStk set ordNumber"
    If InStr(1, txtParent.text, "'") <> 0 Then
    CnnDatabase.Execute "Update OrdersStk Set WoNumber='" + gYearcode + mtype + mprefix + msrl + "'" _
        & " where YearCode+Type+Prefix+Sno+Srl  in (" + txtParent.text + ")"
    End If
    'Call addon.SaveData(gYearcode, "IM", "WO", mtype, mprefix, msrl, Trim(Str(mTouchValue)), datedoc.mDocDate)
    Call FrmItemAddon.SaveData(gYearcode, "IM", "WO", mtype, mprefix, msrl, Trim(Str(mTouchValue)), DateDoc.mDocDate)
    Dim n As Integer
    OpenRsAdd rsAddon, "AddonWo", ""
                rsAddon.AddNew
                NullValueChange rsAddon
                rsAddon!Branch = gBranch
                rsAddon!YearCode = gYearcode
                rsAddon!Type = mtype
                rsAddon!Prefix = mprefix
                rsAddon!srl = msrl
                rsAddon!Docdate = DateDoc.mDocDate
                rsAddon!Authids = gUser
                rsAddon!Authorise = "A00"
                rsAddon!HWserial = gHWSerial
                rsAddon!HWserial2 = gHWSerial2
                rsAddon!EnteredBy = gUser
                For n = 0 To cmbProcess.Count - 1
                    rsAddon.Fields(cmbProcess(n).DataField) = cmbProcess(n).text
                Next
                rsAddon!F319 = cmbProcessF319.text
                rsAddon!F320 = cmbProcessF320.text
                rsAddon!F321 = cmbProcessF321.text
                rsAddon!F322 = cmbProcessF322.text
                rsAddon!F323 = cmbProcessF323.text
                rsAddon!F324 = cmbProcessF324.text
                rsAddon!F325 = cmbProcessF325.text
                rsAddon!F326 = cmbProcessF326.text
                rsAddon!F327 = cmbProcessF327.text
                rsAddon!F328 = cmbProcessF328.text
                rsAddon!F329 = cmbProcessF329.text
                rsAddon!F330 = cmbProcessF330.text
                rsAddon!F331 = cmbProcessF331.text
                rsAddon!F332 = cmbProcessF332.text
                rsAddon!F333 = cmbProcessF333.text
   
                rsAddon.Update
                rsAddon.Close
    
    'Addon Update For Suraj
    
    
    If UCase(txtfinishcode.text) = "SCRAP" Or UCase(txtfinishcode.text) = "WASTE" Then
        Dim mWoLotno As String, MYno As String
        mWoLotno = msrl + "00001"
        mWoLotno = FindValue("Select Max(isnull(Srl,0)) From WorkOrderStk Where Branch ='" + gBranch + "' And YearCode='" + gYearcode + "' And Type = 'SPL' And Left(Srl,11) = '" + mWoLotno + "'")
        MYno = FindValue("Select Max(isnull(Srl,0)) From Yieldsheet Where Branch ='" + gBranch + "' And YearCode='" + gYearcode + "'")
        
        If MYno = "" Then
            MYno = "000001"
        Else
            If (Val(MYno) + 1) > 99999 And (Val(MYno) + 1) < 1000000 Then MYno = Trim(Str(Val(MYno) + 1))
            If (Val(MYno) + 1) > 9999 And (Val(MYno) + 1) < 100000 Then MYno = "0" + Trim(Str(Val(MYno) + 1))
            If (Val(MYno) + 1) > 999 And (Val(MYno) + 1) < 10000 Then MYno = "00" + Trim(Str(Val(MYno) + 1))
            If (Val(MYno) + 1) > 99 And (Val(MYno) + 1) < 1000 Then MYno = "000" + Trim(Str(Val(MYno) + 1))
            If (Val(MYno) + 1) > 9 And (Val(MYno) + 1) < 100 Then MYno = "0000" + Trim(Str(Val(MYno) + 1))
            If (Val(MYno) + 1) < 10 Then MYno = "00000" + Trim(Str(Val(MYno) + 1))
        End If
        If mWoLotno = "" Then
            mWoLotno = msrl + "00001001"
        Else
            If (Val(mWoLotno) + 1) > 99999 And (Val(mWoLotno) + 1) < 1000000 Then mWoLotno = Trim(Str(Val(mWoLotno) + 1))
            If (Val(mWoLotno) + 1) > 9999 And (Val(mWoLotno) + 1) < 100000 Then mWoLotno = "1" + Trim(Str(Val(mWoLotno) + 1))
            If (Val(mWoLotno) + 1) > 999 And (Val(mWoLotno) + 1) < 10000 Then mWoLotno = "10" + Trim(Str(Val(mWoLotno) + 1))
            If (Val(mWoLotno) + 1) > 99 And (Val(mWoLotno) + 1) < 1000 Then mWoLotno = "100" + Trim(Str(Val(mWoLotno) + 1))
            If (Val(mWoLotno) + 1) > 9 And (Val(mWoLotno) + 1) < 100 Then mWoLotno = "1000" + Trim(Str(Val(mWoLotno) + 1))
            If (Val(mWoLotno) + 1) < 10 Then mWoLotno = "00000" + Trim(Str(Val(mWoLotno) + 1))
       End If
        OpenRsView rsWork, "Workorder", "Branch ='" + gBranch + "' And YearCode = '" + gYearcode + "' And Type = '" + gType + "' And Prefix = '" + mprefix + "' And Srl ='" + msrl + "'", "", "*"

        If rsWork.EOF <> True Then
            Do While rsWork.EOF <> True
                Dim rsData As New ADODB.Recordset
                If UCase(gEntrymode) <> "ADD" Then
                        DeleteData "WorkOrder", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='SPL' and prefix='" + mprefix + "' and srl='" + mWoLotno + "'"
                        DeleteData "WorkOrderStk", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='SPL' and prefix='" + mprefix + "' and srl='" + mWoLotno + "'"
                        DeleteData "WorkOrderProcess", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='SPL' and prefix='" + mprefix + "' and srl='" + mWoLotno + "'"
                        DeleteData "AddonWO", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='SPL' and prefix='" + mprefix + "' and srl='" + mWoLotno + "'"
                        DeleteData "Addon@D", "", "Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='SPL' and prefix='" + mprefix + "' and srl='" + mWoLotno + "'"
                End If
                OpenRsAdd rsData, "WorkOrder", ""
                    With rsData
                    rsData.AddNew
                    Call NullValueChange(rsData)
                    !YearCode = gYearcode
                    !MainType = "IV"
                    !SubType = "WO"
                    !Type = "SPL"
                    !srl = mWoLotno
                    !Branch = gBranch
                    !YearCode = gYearcode
                    Dim mSno As String, mSnoCheck As String
                    mSno = "00001"
                    !Sno = rsWork!Sno
                    !Code = rsWork!Code
                    Dim mQty As Double, mqty2 As Double
                    mQty = Round(Val(rsWork!Qty), 2)
                    mqty2 = Round(Val(rsWork!Qty2), 2)
                    !Qty = Round(Val(mQty), 2)
                    !Qty2 = Round(Val(mqty2), 2)
                    !xGrade = rsWork!xGrade
                    !xSpec = rsWork!xSpec
                    !xNoi = rsWork!xNoi
                    !xWFI = rsWork!xWFI
                    !xLength = rsWork!xLength
                    !xThk = rsWork!xThk
                    !xOd = rsWork!xOd
                    !xRadius = rsWork!xRadius
                    !Party = mPartycode
                    !Branch = gBranch
                    !SubType = "WO"
                    !Prefix = mprefix
                    !wodate = DateDoc.mDocDate
                    !Priority = "Low"
                    !Authids = gUser
                    !zQty = !Qty
                    !Docdate = DateDoc.mDocDate
                    !MainType = "IV"
                    !Wono = txtWonumber.text
                    !WODesc = txtwodescr.text
                    !WoParent = rsWork!YearCode + rsWork!Type + rsWork!Sno + rsWork!srl
                    !ReqDate = DateDoc.mDocDate
                    !WOAction = "A"
                    !HWserial = gHWSerial
                    !RevNo = "00001"
                    !HWserial2 = gHWSerial2
                    !RevDate = DateDoc.mDocDate
                    !Pending = 0
                    !Pending2 = 0
                    !DeliveryDate = DateDoc.mDocDate
                    !EnteredBy = gUser
                    !Qty = Round(rsWork!Qty, 3)
                    !Qty2 = Round(rsWork!Qty2, 3)
                    !Authorise = "A00"
                   .Update
                End With
                rsData.Close
                
                rsWork.MoveNext
            Loop
        End If
        rsWork.Close
       
        OpenRsView rsWork, "WorkorderStk", "Branch ='" + gBranch + "' And YearCode = '" + gYearcode + "' And Type = '" + gType + "' And Prefix = '" + mprefix + "' And Srl ='" + msrl + "'", "", "*"
        If rsWork.EOF <> True Then
            Do While rsWork.EOF <> True
                'Dim rsData As New ADODB.Recordset
                OpenRsAdd rsData, "WorkOrderStk", ""
                    With rsData
                    rsData.AddNew
                    Call NullValueChange(rsData)
                    !YearCode = gYearcode
                    !MainType = "IV"
                    !SubType = "WO"
                    !Type = "SPL"
                    !srl = mWoLotno
                    !Branch = gBranch
                    mSno = "00001"
                    !Sno = rsWork!Sno
                    !Code = rsWork!Code
                    mQty = Round(Val(rsWork!Qty), 2)
                    mqty2 = Round(Val(rsWork!Qty2), 2)
                    !Qty = Round(Val(mQty), 2)
                    !Qty2 = Round(Val(mqty2), 2)
                    !xGrade = rsWork!xGrade
                    !xSpec = rsWork!xSpec
                    !xNoi = rsWork!xNoi
                    !xWFI = rsWork!xWFI
                    !xLength = rsWork!xLength
                    !xThk = rsWork!xThk
                    !xOd = rsWork!xOd
                    !xRadius = rsWork!xRadius
                    !Party = mPartycode
                    !Branch = gBranch
                    !SubType = "WO"
                    !Prefix = mprefix
                    !Docdate = DateDoc.mDocDate
                    !Authids = gUser
                    !Docdate = DateDoc.mDocDate
                    !MainType = "IV"
                    !Wono = txtWonumber.text
                    !YearCode = gYearcode
                    !HWserial = gHWSerial
                    !RevNo = "00001"
                    !HWserial2 = gHWSerial2
                    !RevDate = DateDoc.mDocDate
                    !DeliveryDate = DateDoc.mDocDate
                    !EnteredBy = gUser
                    !Qty = Round(rsWork!Qty, 3)
                    If rsWork!unit <> "Nos" Then
                        !Qty2 = Round(rsWork!Qty2, 0)
                    Else
                        !Qty2 = Round(rsWork!Qty2, 3)
                    End If
                   !Authorise = "A00"
                   .Update
                End With
                rsData.Close
                rsWork.MoveNext
            Loop
        End If
        rsWork.Close

            OpenRsAdd rsAddon, "AddonWo", ""
                rsAddon.AddNew
                NullValueChange rsAddon
                rsAddon!Branch = gBranch
                rsAddon!YearCode = gYearcode
                rsAddon!Type = "SPL"
                rsAddon!Prefix = mprefix
                rsAddon!srl = mWoLotno
                rsAddon!Docdate = DateDoc.mDocDate
                rsAddon!Authids = gUser
                rsAddon!Authorise = "A00"
                rsAddon!HWserial = gHWSerial
                rsAddon!HWserial2 = gHWSerial2
                rsAddon!EnteredBy = gUser
                For n = 0 To cmbProcess.Count - 1
                    rsAddon.Fields(cmbProcess(n).DataField) = cmbProcess(n).text
                Next

            rsAddon.Update
            rsAddon.Close

            OpenRsView rsData, "WorkOrderProcess", "Branch ='" + gBranch + "' And YearCode = '" + gYearcode + "' And Type = '" + gType + "' And Prefix = '" + mprefix + "' And Srl ='" + msrl + "'", "", "*"
            If rsData.EOF <> True Then
                Do While rsData.EOF <> True
                    OpenRsAdd rsWork, "WorkOrderProcess", ""
                    With rsWork
                        .AddNew
                        NullValueChange rsWork
                        rsWork!Authids = gUser
                        rsWork!Authorise = "A00"
                        rsWork!Branch = gBranch
                        rsWork!Code = txtfinishcode.text
                        rsWork!Completed = 0
                        rsWork!CompletedDate = DateDoc.mDocDate
                        rsWork!Docdate = DateDoc.mDocDate
                        rsWork!HWserial = gHWSerial
                        rsWork!MainType = "IV"
                        rsWork!Prefix = mprefix
                        rsWork!Process = GridProcess.TextMatrix(x, 2)
                        rsWork!ProcessType = FindValue("Select ProcessType from processmaster where processcode='" + GridProcess.TextMatrix(x, 2) + "' and branch='" + gBranch + "'")
                        rsWork!RevDate = DateDoc.mDocDate
                        rsWork!RevNo = "00001"
                        rsWork!Sno = Val(GridProcess.TextMatrix(x, 1))
                        rsWork!srl = mWoLotno
                        rsWork!Store = GridProcess.TextMatrix(x, 3)
                        rsWork!QtyEqsn = GridProcess.TextMatrix(x, 5)
                        rsWork!Dely = Val(GridProcess.TextMatrix(x, 8))
                        rsWork!TargetDate = GridProcess.TextMatrix(x, 7)
                        rsWork!DeliveryDate = DateAdd("d", rsWork!Dely, rsWork!TargetDate)
                        rsWork!Narr = GridProcess.TextMatrix(x, 9)
                        rsWork!PQty = Val(GridProcess.TextMatrix(x, 10))
                        rsWork!Qty = Val(GridProcess.TextMatrix(x, 11))
                        rsWork!SubType = "WO"
                        rsWork!TouchValue = mTouchValue
                        rsWork!Type = "SPL"
                        rsWork!YearCode = gYearcode
                        rsWork!HWserial2 = gHWSerial
                        rsWork!EnteredBy = gUser
                        rsWork!Authids = gUser
                        .Update
                    End With
                    rsWork.Close
                rsData.MoveNext
            Loop
            End If
            rsData.Close


    Dim mStockSrl As String, mProdStore As String, mDispatchStore As String, mStore As String, mArr() As String

            mStockSrl = FindValue("Select max(Isnull(Srl,0)) From Stock Where Branch ='" + gBranch + "' And YearCode = '" + gYearcode + "' And Type = 'MFG'")
            'mStore = FindValue("Select DefaultStore From Doctypes Where Branch = '" + gBranch + "'  And Code = 'MFG'")
            mStore = ""
            mProdStore = ReadFileInf(App.Path + "\TfatScrap.Inf", "")
            If InStr(mProdStore, "MFG") <> 0 Then
                mProdStore = Mid(mProdStore, InStr(mProdStore, "MFG" + "^") + 4)
                mProdStore = Mid(mProdStore, 1, InStr(mProdStore, "%") - 1)
                mArr = Split(mProdStore, "~")
                Dim i As Integer
                For i = 0 To UBound(mArr())
                    mStore = mStore + "" + mArr(i) + ","
                Next
            End If

            If mStore <> "" Then mStore = Mid(mStore, 1, Len(mStore) - 1)
            'mStore = Replace(mDispatchStore, ",", "")
            mDispatchStore = Left(Right(mStore, 7), 6)
            mProdStore = Left(mStore, 6)

            If (Val(mStockSrl) + 1) > 99999 And (Val(mStockSrl) + 1) < 1000000 Then mStockSrl = Trim(Str(Val(mStockSrl) + 1))
            If (Val(mStockSrl) + 1) > 9999 And (Val(mStockSrl) + 1) < 100000 Then mStockSrl = "0" + Trim(Str(Val(mStockSrl) + 1))
            If (Val(mStockSrl) + 1) > 999 And (Val(mStockSrl) + 1) < 10000 Then mStockSrl = "00" + Trim(Str(Val(mStockSrl) + 1))
            If (Val(mStockSrl) + 1) > 99 And (Val(mStockSrl) + 1) < 1000 Then mStockSrl = "000" + Trim(Str(Val(mStockSrl) + 1))
            If (Val(mStockSrl) + 1) > 9 And (Val(mStockSrl) + 1) < 100 Then mStockSrl = "0000" + Trim(Str(Val(mStockSrl) + 1))
            If (Val(mStockSrl) + 1) < 10 Then mStockSrl = "00000" + Trim(Str(Val(mStockSrl) + 1))


            OpenRsView rsData, "Workorder", "Branch ='" + gBranch + "' And YearCode = '" + gYearcode + "' And Type = '" + gType + "' And Prefix = '" + mprefix + "' And Srl ='" + msrl + "' Group By Unit2,xGrade,Code", "", "Code,Sum(Qty) as Qty,Sum(Qty2) as Qty2,Unit2,xGrade"
            If rsData.EOF <> True Then
                Do While rsData.EOF <> True
                Dim mw As String
                mw = gYearcode + "SPL" + mprefix + mWoLotno
                    If UCase(gEntrymode) <> "ADD" Then CnnDatabase.Execute "Delete From Stock Where Branch ='" + gBranch + "'  And Yearcode='" + gYearcode + "' And Type = 'MFG' And WoNumber = '" + mw + "'"
                    OpenRsAdd rsWork, "Stock", ""
                    With rsWork
                        .AddNew
                        NullValueChange rsWork
                        !YearCode = gYearcode
                        !MainType = "IV"
                        !SubType = "MP"
                        !Type = "MFG"
                        !Prefix = mprefix
                        !srl = mStockSrl
                        !Branch = gBranch
                        !Sno = "00001"
                        !Code = rsData!Code
                        !Notinstock = 0
                        !QCDone = 1
                        !wt = 0
                        !QCRequire = 0
                        !QCDone = 1
                        !CurrName = "INR"
                        !CurrRate = 1
                        !Qty = rsData!Qty
                        !Qty2 = rsData!Qty2
                        !ActualQty = rsData!Qty
                        !unit = FindValue("Select Unit From itemmaster where code = '" + rsData!Code + "'")
                        !WasteFlag = "W"
                        !Store = ""
                        !zQty = !Qty
                        !mfgdate = DateDoc.mDocDate
                        !ExpDate = DateDoc.mDocDate
                        !Chlndate = DateDoc.mDocDate
                        !Pending = 0
                        !Authorise = "A01"
                        !Authids = gUser
                        !prodate = DateDoc.mDocDate
                        !HWserial = gHWSerial
                        !HWserial2 = gHWSerial2
                        !cancelled = 0
                        !WoNumber = gYearcode + "SPL" + mprefix + mWoLotno
                        !EnteredBy = gUser
                        !xGrade = rsData!xGrade
                        !Docdate = DateDoc.mDocDate
                        !Store = mDispatchStore
                        .Update
                        .Close
                    End With

                    OpenRsAdd rsWork, "Stock", ""
                    With rsWork
                        .AddNew
                        NullValueChange rsWork
                        !YearCode = gYearcode
                        !MainType = "IV"
                        !SubType = "MP"
                        !Type = "MFG"
                        !Prefix = mprefix
                        !srl = mStockSrl
                        !Branch = gBranch
                        !Sno = "00002"
                        !Code = rsData!Code
                        !Notinstock = 0
                        !QCDone = 1
                        !wt = 0
                        !QCRequire = 0
                        !QCDone = 1
                        !CurrName = "INR"
                        !CurrRate = 1
                        !Qty = rsData!Qty * -1
                        !Qty2 = rsData!Qty2 * -1
                        !ActualQty = rsData!Qty * -1
                        !unit = FindValue("select Unit from itemmaster where code = '" + rsData!Code + "'")
                        !WasteFlag = "W"
                        !zQty = !Qty * -1
                        !mfgdate = DateDoc.mDocDate
                        !ExpDate = DateDoc.mDocDate
                        !Chlndate = DateDoc.mDocDate
                        !Docdate = DateDoc.mDocDate
                        !Pending = 0
                        !Authorise = "A01"
                        !Authids = gUser
                        !prodate = DateDoc.mDocDate
                        !HWserial = gHWSerial
                        !HWserial2 = gHWSerial2
                        !cancelled = 0
                        !WoNumber = gYearcode + "SPL" + mprefix + mWoLotno
                        !EnteredBy = gUser
                        !xGrade = rsData!xGrade
                        !Store = mProdStore
                        .Update
                        .Close
                    End With
                    
                    
                    OpenRsAdd rsWork, "YieldSheet", ""
                    With rsWork
                    rsWork.AddNew
                    Call NullValueChange(rsWork)
                      !srl = MYno
                      !Branch = gBranch
                      !YearCode = gYearcode
                      !PlanningcopyNo = gYearcode + "SPL" + "        " + mWoLotno
                      !Rmkgs = Round(Val(rsData!Qty), 2)
                      !FinishKgs = Round(Val(rsData!Qty), 2)
                      !Rmnos = Round(Val(rsData!Qty2), 2)
                      !Finishnos = Round(Val(rsData!Qty2), 2)
                      !Docdate = DateDoc.mDocDate
                      .Update
                    End With
                    rsWork.Close
               
                    rsData.MoveNext
                Loop
            End If

    End If

    Me.MousePointer = vbDefault
    
    CnnDatabase.CommitTrans
    If Entrymode = "Edit" Then
        cmdExit_Click
    Else
        addon.deletedatafromtmp
        cmdExit_Click
    End If
End Function

Private Function defvartrtype()
    Dim rsType As New ADODB.Recordset
    OpenRsView rsType, "DocTypes", " Code='" + mtype + "' and Branch='" + gBranch + "'"
    If rsType.EOF = False Then
        frmworkord.Caption = rsType!Name + " - " + gEntrymode
        mvauto = IIf(rsType!VAuto = "Y", True, False)
        lblheading.Caption = rsType!Name
    End If
    rsType.Close
End Function

Private Sub printdoc_printdoc()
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
    If mtype = "MWL" Then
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
Private Sub GridFinish_DblClick()
    If UCase(Entrymode) = "PRINT" Then Exit Sub
    If UCase(Entrymode) = "EDIT" Then
        Dim ms As String
        ms = FindValue("Select YearCode+Type+Sno+Srl From " + mTempFile + " Where Sno ='" + GridFinish.TextMatrix(GridFinish.RowSel, 1) + "'")
        If FindValue("SElect isnull(Srl,'') From Workorder Where Branch='" + gBranch + "' and WoParent = '" + ms + "'") <> "" Then
            MsgBox "Planning Copy already Issued, Cannot added RM", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    'If UCase(Entrymode) = "EDIT" And UCase(gUser) <> "SUPER" Then Exit Sub
    Dim iSno As Integer
    iSno = GridFinish.TextMatrix(GridFinish.RowSel, 1)
    Dim mLinkSno As String
    mLinkSno = GridFinish.TextMatrix(GridFinish.RowSel, 1)
    
    GridFinish.Row = GridFinish.RowSel
    GridFinish.Col = 1
    GridFinish.CellBackColor = vbGreen
    
   If iSno <= 9 Then
        mSno = GetSnoIncrease(mSno, 4, mtempfileRM, "Sno", "ProcessCode='" + mLinkSno + "'")
        If iSno = Left(mSno, 1) Then
            mSno = mSno
        Else
            mSno = CStr(iSno) + mSno
        End If
   ElseIf iSno > 9 And iSno <= 99 Then
        mSno = GetSnoIncrease(mSno, 3, mtempfileRM, "Sno", "ProcessCode='" + mLinkSno + "'")
        If iSno = Left(mSno, 2) And mSno <> "001" Then
            mSno = mSno
        Else
            mSno = CStr(iSno) + mSno
        End If
   ElseIf iSno > 99 And Len(iSno) <= 999 Then
        mSno = GetSnoIncrease(mSno, 2, mtempfileRM, "Sno", "ProcessCode='" + mLinkSno + "'")
          If iSno = Left(mSno, 3) And mSno <> "01" Then
            mSno = mSno
        Else
            mSno = CStr(iSno) + mSno
        End If
   ElseIf iSno > 999 And iSno <= 9999 Then
        mSno = GetSnoIncrease(mSno, 1, mtempfileRM, "Sno", "ProcessCode='" + mLinkSno + "'")
           If iSno = Left(mSno, 4) And mSno <> "1" Then
            mSno = mSno
        Else
            mSno = CStr(iSno) + mSno
        End If
   Else
        mSno = iSno
        'mSno = CStr(iSno) + mSno
   End If
    If UCase(gEntrymode) <> "ADD" Then
        Dim rsStock As New ADODB.Recordset
'        OpenRsView rsStock, mtempfileRM, " sno='" + mSno + "'", ""
'        If rsStock.EOF = False Then
'            entrymodep = "Edit"
'            'lockcontroltagwise frmworkord, False, ""
'            Frame5.Visible = True
'            txtsno.text = rsStock!Sno
'            cmbitemcode.text = rsStock!Code
'            Call allocation.GetData(cmbitemcode.text)
'            Call allocation.EditData(rsStock)
'            txtNarr.text = rsStock!Narr
'            'LblUnit.Caption = rsStock!Unit
'            rsItemCode.MoveFirst
'            rsItemCode.Find ("code='" + cmbitemcode.text + "'")
'            If rsItemCode.EOF = False Then cmbitemname.text = rsItemCode.Fields("name")
'            Call txtqty.GetData(Abs(rsStock!Qty))
'            Call txtqty2.GetData(Abs(rsStock!Qty2))
'        Else
'            With GridFinish
'            .Row = .RowSel
'            For i = 0 To (.Cols - 1)
'                .Col = i
'                If .CellBackColor = vbGreen Then
'                    '.CellBackColor = vbWhite
'                    On Error Resume Next
'                        mSno = gridprod.TextMatrix(gridprod.RowSel, 1)
'                        'Dim rsStock As New ADODB.Recordset
'                        OpenRsView rsStock, mtempfileRM, " sno='" + mSno + "'", ""
'                        If rsStock.EOF = False Then
'                            entrymodep = "Edit"
'                            'lockcontroltagwise frmworkord, False, ""
'                            Frame5.Visible = True
'                            txtsnoRM.text = rsStock!Sno
'                            cmbitemcodeRm.text = rsStock!Code
'                            Call allocationRM.GetData(cmbitemcodeRm.text)
'                            Call allocationRM.EditData(rsStock)
'                            TxtNarrRM.text = rsStock!Narr
'                            rsItemCode.MoveFirst
'                            rsItemCode.Find ("code='" + cmbitemcodeRm.text + "'")
'                            If rsItemCode.EOF = False Then cmbitemnameRM.text = rsItemCode.Fields("name")
'                            Call txtqtyRM.GetData(Abs(rsStock!Qty))
'                            Call txtQty2Rm.GetData(Abs(rsStock!Qty2))
'                        End If
'                        rsStock.Close
'                    'gridprod.RemoveItem GridFinish.RowSel
'                    'CnnDatabase.Execute "Delete from " + mtempfileRM + " Where Sno = '" + mSno + "'"
'                    'Call griddataentrysetting("DataEntry - WorkOrder RM", " from " + mtempfileRM + " as a inner join itemmaster on itemmaster.code=a.code order by sno", gridprod)
'                Else
'                        .CellBackColor = vbGreen
'                        Frame5.Visible = True
'                        txtsno.text = mSno
'                        cmbitemcode.text = ""
'                        cmbitemname.text = ""
'                        txtqty.GetData 0
'                        txtqty2.GetData 0
'                End If
'                Next
'            End With
'        End If
'        rsStock.Close
'        Call griddataentrysetting("DataEntry - WorkOrder RM", " from " + mtempfileRM + " as a inner join itemmaster on itemmaster.code=a.code order by sno", gridprod)
        entrymodep = "Add"
        'cmbitemcode.SetFocus
        Dim mRow As Integer, mCol As Integer
        mRow = GridFinish.RowSel
        With GridFinish
            
                        Frame5.Visible = True
                        txtsno.text = mSno
                        'Call comboboxaddfromdata(cmbitemcodeRm, "select code from itemmaster where flag='L' order by code", "code")
                        'Call comboboxaddfromdata(cmbitemnameRM, "select name from itemmaster where flag='L' order by name", "name")
                        LblPSno.Caption = mLinkSno
                        LblPSno.Visible = True
                        'Call allocationRM.GetData(cmbitemcodeRm.text)
                        cmbitemcode.text = ""
                        cmbitemname.text = ""
                        txtqty.GetData 0
                        txtqty2.GetData 0
        End With
    Else
        entrymodep = "Add"
        'cmbitemcode.SetFocus
     '   Dim mRow As Integer, mCol As Integer
        mRow = GridFinish.RowSel
        With GridFinish
            
                        Frame5.Visible = True
                        txtsno.text = mSno
                        'Call comboboxaddfromdata(cmbitemcodeRm, "select code from itemmaster where flag='L' order by code", "code")
                        'Call comboboxaddfromdata(cmbitemnameRM, "select name from itemmaster where flag='L' order by name", "name")
                        LblPSno.Caption = mLinkSno
                        LblPSno.Visible = True
                        'Call allocationRM.GetData(cmbitemcodeRm.text)
                        cmbitemcode.text = ""
                        cmbitemname.text = ""
                        txtqty.GetData 0
                        txtqty2.GetData 0
        End With
    'lockcontroltagwise frmworkord, False, ""
    End If
End Sub
Private Sub gridprod_DblClick()
    If UCase(Entrymode) = "PRINT" Then Exit Sub
    If UCase(Entrymode) = "EDIT" Then
        Dim ms As String
        ms = FindValue("Select YearCode+Type+Sno+Srl From " + mTempFile + " Where Sno ='" + GridFinish.TextMatrix(GridFinish.RowSel, 1) + "'")
        If FindValue("SElect isnull(Srl,'') From Workorder Where Branch='" + gBranch + "' and WoParent = '" + ms + "'") <> "" Then
            MsgBox "Planning Copy already Issued, Cannot added RM", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
   ' If UCase(Entrymode) = "EDIT" And UCase(gUser) <> "SUPER" Then Exit Sub
    mSno = gridprod.TextMatrix(gridprod.RowSel, 1)
    Dim rsStock As New ADODB.Recordset
    OpenRsView rsStock, mtempfileRM, " sno='" + mSno + "'", ""
    If rsStock.EOF = False Then
        entrymodep = "Edit"
        'lockcontroltagwise frmworkord, False, ""
        frameprod.Visible = True
        txtsnoRM.text = rsStock!Sno
        LblPSnoRM.Caption = rsStock!processcode
        cmbitemcodeRm.text = rsStock!Code
        Call allocationRM.GetData(cmbitemcodeRm.text)
        Call allocationRM.EditData(rsStock)
        TxtNarrRM.text = rsStock!Narr
        lblunitRM.Caption = rsStock!unit
        rsItemCode.MoveFirst
        rsItemCode.Find ("code='" + cmbitemcodeRm.text + "'")
        If rsItemCode.EOF = False Then cmbitemnameRM.text = rsItemCode.Fields("name")
        allocationRM.mAllocationCanEdit = "OD THK GRADE LENGTH SPEC NOI"
        Call txtqtyRM.GetData(Abs(rsStock!Qty))
        Call txtQty2Rm.GetData(Abs(rsStock!Qty2))
    End If
    rsStock.Close
    Call griddataentrysetting("DataEntry - WorkOrder RM", " from " + mtempfileRM + " as a inner join itemmaster on itemmaster.code=a.code order by sno", gridprod)
End Sub


Private Sub txtfinishcode_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtfinishqty_LostFocus()
    On Error Resume Next
    Call allocationf.UnitConvertion(txtfinishcode.text, mtype, mprefix, msrl, "00999", txtfinishqty, txtfinishqty2, lblfinishunit.Caption, cmbfinishunit2.text, mTempAlloc, True)
End Sub

Private Sub txtfinishqty2_LostFocus()
    If Val(txtfinishqty.text) = 0 Then Call allocationf.UnitConvertion(txtfinishcode.text, mtype, mprefix, msrl, "00999", txtfinishqty, txtfinishqty2, lblfinishunit.Caption, cmbfinishunit2.text, mTempAlloc, False)
End Sub

Private Sub txtparent_DblClick()
    If cmbparent.text = "" Then Exit Sub
    mOrdRitesh = ""
    frmpickdata.mRepCode = ""
    frmpickdata.Tag = ""
    If cmbparent.text = "W.O." Then
        mPickFrom = "WorkOrder"
        frmpickdata.Tag = "WOWorkOrder"
    ElseIf cmbparent.text = "S.O." Then
        mPickFrom = "OrdersStk"
        frmpickdata.Tag = "SOrder"
        frmpickdata.mMultiSelect = True
        'frmpickdata.mMultiSelect = false
    ElseIf cmbparent.text = "M.R." Then
        mPickFrom = "IndentStk"
        Dim mIndType As String
        mIndType = ""
        If Dir(App.Path + "\TfatIndentPickup.Inf") <> "" Then
            mIndType = GetIndType(gType)
            'mIndType = ReadFile(App.Path + "\TfatIndentPickup.Inf", "")
            'If InStr(mIndType, gType + "-") <> 0 Then
            '    mIndType = Mid(mIndType, InStr(mIndType, gType))
            '    mIndType = Mid(mIndType, 1, InStr(mIndType, "^") - 1)
            'Else
            '    mIndType = ""
            'End If
        End If
        frmpickdata.Tag = "IndentFetch"
        
        frmpickdata.mRepStr = "Select I.YearCode,I.Type,I.Prefix,I.Srl,I.Sno,Convert(varchar(10),I.DocDate,103) as [Doc Date]," _
            & "I.Code as [Product COde],M.Name as [Product Name],I.xGrade as Grade,I.xOD as OD,I.xThk as Thickness,I.xLength as Length" _
            & " from IndentStk I " _
            & " Inner Join ItemMaster M on M.Code=I.Code" _
            & " where (I.cancFlag = 0 And I.CloseFlag = 0) And I.Subtype = 'MR' And I.Pending>0 And I.Branch='" + gBranch + "'" _
            & " And I.YearCode+I.Type+I.Prefix+I.Sno+I.Srl Not In (Select Distinct WOParent From WorkOrder Where Right(Type,1)<>'L') " _
            & "" + IIf(mIndType <> "", " And  I.Type in (" + mIndType + ") ", "")
    End If
    frmpickdata.Show vbModal
    If frmpickdata.Tag <> "" Then PickParent
    Unload frmpickdata
End Sub

Private Sub txtparent_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtqty_LostFocus()
      If Val(txtqty2.text) = 0 Then Call allocation.UnitConvertion(cmbitemcode.text, mtype, mprefix, msrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, "NOs", mTempAlloc, True)
End Sub

Private Sub txtQty_nextsetfocus()
    txtqty2.SetFocus
End Sub

Public Function PickParent()
    'CnnDatabase.Execute "Delete from " + mTempFile + ""
    txtParent.text = frmpickdata.Tag
    'Unload frmpickdata
    Dim rspick As New ADODB.Recordset
   ' OpenRsView rspick, mPickFrom, " yearcode+type+prefix+Sno+srl='" + txtParent.text + "'"
    If UCase(mPickFrom) = "ORDERSSTK" Then
        'Changes on 27/12/2022
        'OpenRsView rspick, mPickFrom, " yearcode+type+prefix+srl = '" + txtParent.text + "' And Ordersstk.Pending>0  And (Ordersstk.cancflag = 0 And Ordersstk.Closeflag = 0) And Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl not in (Select Distinct WoParent From WorkORder W Where Right(W.Type,1)<>'L')  Order BY Sno"
        OpenRsView rspick, mPickFrom, " yearcode+type+prefix+Sno+srl in (" + txtParent.text + ") And Ordersstk.Pending>0  And (Ordersstk.cancflag = 0 And Ordersstk.Closeflag = 0) And Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl not in (Select Distinct WoParent From WorkORder W Where Right(W.Type,1)<>'L')  Order BY Sno"
    Else
        OpenRsView rspick, mPickFrom, " yearcode+type+prefix+srl = '" + txtParent.text + "' And Pending>0 And (Closeflag= 0 And cancflag = 0)  And Indentstk.YearCode+Indentstk.Type+Indentstk.Prefix+Indentstk.Sno+Indentstk.Srl not in (Select Distinct WoParent From WorkORder W Where Right(W.Type,1)<>'L')  "
    End If
    If rspick.EOF = False Then
        rspick.MoveFirst
         Do While rspick.EOF <> True
            txtWonumber.text = rspick!Type + "/" + rspick!srl + "/" + Trim(Str(Val(rspick!Sno)))
            'txtwonumber.text = rspick!Type + "/" + rspick!srl + "/"
            txtfinishcode.text = rspick!Code
            lblfinishunit.Caption = rspick!unit
            lbl42.Caption = Left(rspick!srl, 2)
            rsItemCode.MoveFirst
            rsItemCode.Find ("code='" + rspick!Code + "'")
            If rsItemCode.EOF = False Then txtfinishname.text = rsItemCode!Name
            'Call allocationf.GetData(rspick!Code)
            'Call allocationf.PickDataFromTable(rspick)
            'txtfinishqty2.text = FindValue("Select Isnull(Qty2,0) From Orders Where yearcode+type+prefix+srl = '" + txtParent.text + "'")
            'mOrdRitesh = rspick!YearCode + rspick!Type + rspick!Prefix + rspick!Sno + rspick!srl
            'FrmItemAddon.SetData
            'FrmItemAddon.PickData
            
            For i = 0 To cmbfinishunit2.ListCount - 1
                cmbfinishunit2.ListIndex = i
                If cmbfinishunit2.text = "Pcs" Then
                    Exit For
                End If
            Next
            
            Dim rsStock As New ADODB.Recordset
               entrymodep = "Add"
                   rsStock.CursorLocation = adUseClient
                   rsStock.Open "Select * from " + mTempFile + " where sno='" + rspick!Sno + "'", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
                   If rsStock.EOF = False Then
                        rsStock.Close
                        rspick.MoveNext
                   Else
                        If entrymodep = "Add" Then
                                 rsStock.Close
                                 rsStock.CursorLocation = adUseClient
                                 rsStock.Open "select * from " + mTempFile + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
                                 rsStock.AddNew
                        Else
                            rsStock.Close
                            rsStock.CursorLocation = adUseClient
                            rsStock.Open "Select * from " + mTempFile + " where sno='" + txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
                            If rsStock.EOF = True Then
                                rsStock.Close
                                rsStock.CursorLocation = adUseClient
                                rsStock.Open "select * from " + mTempFile + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
                                rsStock.AddNew
                            End If
                        End If
                        With rsStock
                            Call NullValueChange(rsStock)
                            !YearCode = gYearcode
                            !MainType = "IV"
                            !SubType = "WO"
                            !Type = mtype
                            !srl = msrl
                            !Branch = gBranch
                            Dim mSno As String, mSnoCheck As String
                            mSno = "00001"
                            !Sno = rspick!Sno
                            !Code = rspick!Code
                            Dim mQty As Double, mqty2 As Double
                            mQty = Round(Val(rspick!Qty), 2)
                            mqty2 = Round(Val(rspick!Qty2), 2)
                            !Qty = Round(Val(mQty), 2)
                            !Qty2 = Round(Val(mqty2), 2)
                            !xGrade = rspick!xGrade
                            !xSpec = rspick!xSpec
                            !xNoi = rspick!xNoi
                            !xWFI = rspick!xWFI
                            !xLength = rspick!xLength
                            !xThk = rspick!xThk
                            !xOd = rspick!xOd
                            !xRadius = rspick!xRadius
                            !Party = mPartycode
                            !Branch = gBranch
                            !SubType = "WO"
                            !Prefix = mprefix
                            !wodate = DateDoc.mDocDate
                            !Priority = "Low"
                            !Authids = gUser
                            !zQty = !Qty
                            !Docdate = DateDoc.mDocDate
                            !MainType = "IV"
                            !Type = mtype
                            !srl = msrl
                            !Wono = txtWonumber.text
                            !WODesc = txtwodescr.text
                            !WoParent = rspick!YearCode + rspick!Type + rspick!Prefix + rspick!Sno + rspick!srl
                            !ReqDate = DateDoc.mDocDate
                            !WOAction = "A"
                            !YearCode = gYearcode
                            !HWserial = gHWSerial
                            !RevNo = "00001"
                            !HWserial2 = gHWSerial2
                            !RevDate = DateDoc.mDocDate
                            !Pending = Round(!Qty, 3)
                            !Pending2 = Round(!Qty2, 3)
                            !DeliveryDate = DateDoc.mDocDate
                            !EnteredBy = gUser
                            !Qty = Round(rspick!Qty, 3)
                            If rspick!unit <> "Nos" Then
                             !Qty2 = Round(rspick!Qty2, 0)
                            Else
                              !Qty2 = Round(rspick!Qty2, 3)
                            End If
                            !Authorise = "N00"
                            .Update
                            'Call prodaddon.TempSaveData("IM", "WO", mtype, mprefix, msrl, txtSno.text, CmbItemCode.text)
                        End With
                        rsStock.Close
                        rspick.MoveNext
                    End If
    Loop
    rspick.Close
            If UCase(mPickFrom) = "WORKORDER" Then
                txtParent.text = rspick!YearCode + rspick!Type + rspick!Prefix + rspick!srl
                lblfinishunit.Caption = rspick!unit
                Call txtqty.GetData(Round(rspick!Qty, 2))
                'For Suraj
                If gHWSerial = "SPL079" Then
                    Call comboboxaddfromdata(cmbfinishunit2, "select unit1code from unitconversion where code='" + txtfinishcode.text + "'", "unit1code")
                    'Suraj Stainess Second unit set "Pcs"
                    For i = 0 To cmbfinishunit2.ListCount - 1
                        cmbfinishunit2.ListIndex = i
                        If cmbfinishunit2.text = "Pcs" Then Exit For
                    Next
                    Call allocationf.UnitConvertion(txtfinishcode.text, mtype, mprefix, msrl, "00999", txtfinishqty, txtfinishqty2, lblfinishunit.Caption, cmbfinishunit2.text, mTempAlloc, True)
                End If
            ElseIf UCase(mPickFrom) <> "ORDERSSTK" And UCase(mPickFrom) <> "WORKORDER" And UCase(mPickFrom) <> "INDENTSTK" Then
                txtParent.text = rspick!YearCode + rspick!Type + rspick!Prefix + rspick!srl
                lblfinishunit.Caption = rspick!unit
                'Call txtFinishQty.GetData(rspick!Qty)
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
                        'Call allocationf.UnitConvertion(txtfinishcode.text, mtype, mprefix, msrl, "00999", txtfinishqty, txtfinishqty2, lblfinishunit.Caption, cmbfinishunit2.text, mTempAlloc, True)
                    End If
                End If
            End If
            'txtSrl.text = Right(rspick!Srl, 4) + Right(rspick!Sno, 3)
           ' txtsrl.text = rspick!srl + Right(rspick!sno, 3)
        End If
    
    If UCase(mPickFrom) = "ORDERSSTK" Then
    txtfinishqty.text = FindValue("Select Isnull(sum(Case When (Ordersstk.Unit='Nos' or Ordersstk.Unit ='Pcs') then Round(Qty,0) Else Round(Qty,6) End),0) From Ordersstk Where yearcode+type+prefix+sno+srl in (" + txtParent.text + ")")
    '27/12/2022
    'txtfinishqty2.text = FindValue("Select Isnull(sum(Qty2),0) From Ordersstk Where yearcode+type+prefix+sno+srl = '" + txtParent.text + "'")
    txtfinishqty2.text = FindValue("Select Isnull(sum(Qty2),0) From Ordersstk Where yearcode+type+prefix+sno+srl in (" + txtParent.text + ")")
    
    Else
    txtfinishqty.text = FindValue("Select Isnull(sum(Case When (Ordersstk.Unit='Nos' or Ordersstk.Unit ='Pcs') then Round(Qty,0) Else Round(Qty,6) End),0) From Ordersstk Where yearcode+type+prefix+sno+srl in ('" + txtParent.text + "')")
    '27/12/2022
    'txtfinishqty2.text = FindValue("Select Isnull(sum(Qty2),0) From Ordersstk Where yearcode+type+prefix+sno+srl = '" + txtParent.text + "'")
    txtfinishqty2.text = FindValue("Select Isnull(sum(Qty2),0) From Ordersstk Where yearcode+type+prefix+sno+srl in ('" + txtParent.text + "')")
    End If
    griddataentrysetting "DataEntry - WorkOrder Finish", " from " + mTempFile + " as a inner join itemmaster on itemmaster.code=a.code order by sno", GridFinish
End Function
Public Function pickprocess()
    If GridProcess.TextMatrix(1, 1) <> "" Then
        GridProcess.Rows = GridProcess.Rows + 1
        mRow = GridProcess.Rows - 1
    Else
        mRow = 1
    End If
    GridProcess.TextMatrix(mRow, 2) = frmpickdata.mlinkdocno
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
    'If cmbFinalStore.text <> "" And mtype = "WST" Then mFinalStore = FindValue("select code from stores where name='" + cmbFinalStore.text + "' and branch='" + gBranch + "'")
    OpenRsAdd rsWork, "", "Select * from addonwo where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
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
            '!F026 = txtF026.text 'No. of Cycle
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
                !Party = mPartycode
                !Branch = gBranch
                !SubType = "WO"
                !Prefix = mprefix
                !Code = txtfinishcode.text
                !wodate = DateDoc.mDocDate
                !Qty = Val(GridLot.TextMatrix(i, 2))
                !Priority = "Low"
                !TouchValue = mTouchValue
                !Authids = gUser
                !zQty = Trim(Str(txtfinishqty.text))
                !Docdate = DateDoc.mDocDate
                !MainType = "IV"
                !Type = mTypeLot
                !srl = Right(msrl, 4) + GridLot.TextMatrix(i, 1)
                !Wono = txtWonumber.text
                !WODesc = txtwodescr.text
                !WoParent = gYearcode + mtype + mprefix + msrl
                !ReqDate = DateDoc.mDocDate
                !Authorise = "A00"
                !WOAction = "A"
                !YearCode = gYearcode
                !HWserial = gHWSerial
                !RevNo = "00001"
                allocationf.SaveData rsWork
                
                !HWserial2 = gHWSerial2
                !RevDate = DateDoc.mDocDate
                !Pending = txtfinishqty.text
                !DeliveryDate = DateDoc.mDocDate
                !EnteredBy = gUser
                !Sno = ""
                .Update
            End With
            rsWork.Close
                
            OpenRsAdd rsWork, "", "select * from addonwo where 1=2"
            With rsWork
                .AddNew
                NullValueChange rsWork
                !Branch = gBranch
                !YearCode = gYearcode
                !Type = mTypeLot
                !Prefix = mprefix
                !srl = Right(msrl, 4) + GridLot.TextMatrix(i, 1)
                !Docdate = DateDoc.mDocDate
                !Authids = gUser
                !Authorise = "A00"
                !HWserial = gHWSerial
                !HWserial2 = gHWSerial2
                !EnteredBy = gUser
                !F001 = txtfinishqty2.text
                .Update
            End With
            rsWork.Close
        Next
    End If
End Function
Private Function GetDataEdit()
    OpenRsView rsWork, "WorkOrder", " Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and srl='" + msrl + "'", ""
    If rsWork.EOF = False Then
        mtype = rsWork!Type
        mprefix = rsWork!Prefix
        msrl = rsWork!srl
        DateDoc.getdate rsWork!Docdate
        txtsrl.text = rsWork!srl
        txtfinishcode.text = rsWork!Code
        txtfinishname.text = FindValue("select name from itemmaster where code='" + rsWork!Code + "'")
        'txtfinishQty.text = rsWork!Qty
        txtWonumber.text = rsWork!Wono
        cmbparent.ListIndex = 0
        txtParent.text = rsWork!WoParent
        'Call allocationf.GetData(rsWork!Code)
        'Call allocationf.PickDataFromTable(rsWork)
        'Call comboboxaddfromdata(cmbfinishunit2, "select unit1code from unitconversion where code='" + txtfinishcode.text + "'", "unit1code")
        If gCompany = "SURAJ" Then
            cmbfinishunit2.Visible = True
            txtfinishconverter.Visible = True
            txtfinishqty2.Visible = True
            'cmbfinishunit2.text = rswork!unit2
            'txtfinishqty2.getdata rswork!qty2
        End If
        
        'Rawmaterial/Labour
        CnnDatabase.Execute "Insert into " + mTempFile + " select * from workorder where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        CnnDatabase.Execute "Insert into " + mtempfileRM + " select * from workorderStk where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        CnnDatabase.Execute "Insert into " + mTempItemAddon + " select * from Addon@D where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        
        Call griddataentrysetting("DataEntry - WorkOrder RM", " from " + mtempfileRM + " as a inner join itemmaster on itemmaster.code=a.code order by a.ProcessCode,sno", gridprod)
        Call griddataentrysetting("DataEntry - WorkOrder Finish", " from " + mTempFile + " as a inner join itemmaster on itemmaster.code=a.code order by sno", GridFinish)
        
'        If UCase(gUser) <> "SUPER" Then
'            gridprod.Enabled = False
'            GridFinish.Enabled = False
'            GridProcess.Enabled = False
'        End If
        
        'Process
        Dim rsproc As New ADODB.Recordset
        OpenRsView rsproc, "WorkOrderProcess", " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and Left(srl,6)='" + msrl + "' order by sno", ""
        If rsproc.RecordCount > 0 Then
            GridProcess.Rows = 1
            rsproc.MoveFirst
            Do Until rsproc.EOF
                GridProcess.Rows = GridProcess.Rows + 1
                GridProcess.TextMatrix(GridProcess.Rows - 1, 0) = rsproc!Sno
                GridProcess.TextMatrix(GridProcess.Rows - 1, 1) = rsproc!Sno
                GridProcess.TextMatrix(GridProcess.Rows - 1, 2) = FindValue("select processcode from processmaster where ProcessType='" + rsproc!ProcessType + "' and branch='" + gBranch + "'")
                GridProcess.TextMatrix(GridProcess.Rows - 1, 3) = rsproc!Store
                GridProcess.TextMatrix(GridProcess.Rows - 1, 4) = FindValue("Select Name From Stores Where Code = '" + rsproc!Store + "' And Branch ='" + gBranch + "'")
                GridProcess.TextMatrix(GridProcess.Rows - 1, 6) = rsproc!QtyEqsn
                GridProcess.TextMatrix(GridProcess.Rows - 1, 5) = rsproc!QtyEqsn
                GridProcess.TextMatrix(GridProcess.Rows - 1, 8) = rsproc!Dely
                GridProcess.TextMatrix(GridProcess.Rows - 1, 7) = rsproc!TargetDate
                GridProcess.TextMatrix(GridProcess.Rows - 1, 9) = rsproc!Narr
                GridProcess.TextMatrix(GridProcess.Rows - 1, 10) = rsproc!PQty
                GridProcess.TextMatrix(GridProcess.Rows - 1, 11) = rsproc!Qty
                rsproc.MoveNext
            Loop
            If GridProcess.Rows > 1 Then GridProcess.FixedRows = 1
        End If
        rsproc.Close
        
        'AddonWo Edit
        addon.GetDataEdit "WO", gYearcode, gBranch, mtype, mprefix, msrl
                
        'Addon Detail of Suraj Stainless
        If gCompany = "SURAJ" Then
'            Dim rsAddon As New ADODB.Recordset
'            OpenRsView rsAddon, "AddonWo", " YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
'            If rsAddon.RecordCount > 0 Then
'                'txtfinishqty2.GetData rsAddon!F001
'                txtF002.GetData Val(rsAddon!F002)
'                txtF003.GetData Val(rsAddon!F003)
'                txtF004.GetData Val(rsAddon!F004)
'                txtF005.GetData Val(rsAddon!F005)
'                txtF006.GetData Val(rsAddon!F006)
'                txtF007.GetData Val(rsAddon!F007)
'                txtF008.GetData Val(rsAddon!F008)
'
'                'No. of Cycle For STD WOrkOrder
'                Dim mNo As Integer
'                Dim mfld As String
'
'            End If
'            rsAddon.Close
       Dim rsFind As New ADODB.Recordset
       OpenRsView rsFind, "AddonWo", "Yearcode='" + gYearcode + "' and Type='" + gType + "' and Srl='" + gSrl + "'", ""
       If rsFind.EOF = False Then
            For i = 0 To rsFind.Fields.Count - 1
'                If UCase(gUser) <> "SUPER" Then
'                    cmbProcess(0).Enabled = False
'                    cmbProcess(1).Enabled = False
'                    cmbProcess(2).Enabled = False
'                    cmbProcess(3).Enabled = False
'                    cmbProcess(4).Enabled = False
'                    cmbProcess(5).Enabled = False
'                    cmbProcess(6).Enabled = False
'                    cmbProcess(7).Enabled = False
'                    cmbProcess(8).Enabled = False
'                    cmbProcess(9).Enabled = False
'                    cmbProcess(10).Enabled = False
'                    cmbProcess(11).Enabled = False
'                    cmbProcess(12).Enabled = False
'                    cmbProcess(13).Enabled = False
'                    cmbProcess(14).Enabled = False
'                    cmbProcess(15).Enabled = False
'                    cmbProcess(16).Enabled = False
'                    cmbProcess(17).Enabled = False
'                    cmbProcess(18).Enabled = False
'                    cmbProcess(19).Enabled = False
'                Else
                    cmbProcess(0).Enabled = True
                    cmbProcess(1).Enabled = True
                    cmbProcess(2).Enabled = True
                    cmbProcess(3).Enabled = True
                    cmbProcess(4).Enabled = True
                    cmbProcess(5).Enabled = True
                    cmbProcess(6).Enabled = True
                    cmbProcess(7).Enabled = True
                    cmbProcess(8).Enabled = True
                    cmbProcess(9).Enabled = True
                    cmbProcess(10).Enabled = True
                    cmbProcess(11).Enabled = True
                    cmbProcess(12).Enabled = True
                    cmbProcess(13).Enabled = True
                    cmbProcess(14).Enabled = True
                    cmbProcess(15).Enabled = True
                    cmbProcess(16).Enabled = True
                    cmbProcess(17).Enabled = True
                    cmbProcess(18).Enabled = True
                    cmbProcess(19).Enabled = True
 '               End If
                If rsFind!F213 <> "" Then
                     ComboDataSelect cmbProcess(0), rsFind!F213
                End If
                If rsFind!F214 <> "" Then
                    ComboDataSelect cmbProcess(1), rsFind!F214
                End If
                If rsFind!F215 <> "" Then
                    ComboDataSelect cmbProcess(2), rsFind!F215
                End If
                If rsFind!F216 <> "" Then
                    ComboDataSelect cmbProcess(3), rsFind!F216
                End If
                If rsFind!F217 <> "" Then
                    ComboDataSelect cmbProcess(4), rsFind!F217
                End If
                If rsFind!F218 <> "" Then
                    ComboDataSelect cmbProcess(5), rsFind!F218
                End If
                If rsFind!F219 <> "" Then
                    ComboDataSelect cmbProcess(6), rsFind!F219
                End If
                If rsFind!F220 <> "" Then
                    ComboDataSelect cmbProcess(7), rsFind!F220
                End If
                If rsFind!F221 <> "" Then
                    ComboDataSelect cmbProcess(8), rsFind!F221
                End If
                If rsFind!F222 <> "" Then
                    ComboDataSelect cmbProcess(9), rsFind!F222
                End If
                If rsFind!F223 <> "" Then
                    ComboDataSelect cmbProcess(10), rsFind!F223
                End If
                If rsFind!F224 <> "" Then
                    ComboDataSelect cmbProcess(11), rsFind!F224
                End If
                If rsFind!F225 <> "" Then
                    ComboDataSelect cmbProcess(12), rsFind!F225
                End If
                If rsFind!F226 <> "" Then
                    ComboDataSelect cmbProcess(13), rsFind!F226
                End If
                If rsFind!F227 <> "" Then
                    ComboDataSelect cmbProcess(14), rsFind!F227
                End If
                If rsFind!F228 <> "" Then
                    ComboDataSelect cmbProcess(15), rsFind!F228
                End If
                If rsFind!F229 <> "" Then
                    ComboDataSelect cmbProcess(16), rsFind!F229
                End If
                If rsFind!F230 <> "" Then
                    ComboDataSelect cmbProcess(17), rsFind!F230
                End If
                If rsFind!F231 <> "" Then
                    ComboDataSelect cmbProcess(18), rsFind!F231
                End If
                If rsFind!F232 <> "" Then
                    ComboDataSelect cmbProcess(19), rsFind!F232
                End If
                                    If rsFind!F319 <> "" Then
                        ComboDataSelect cmbProcessF319, rsFind!F319
                    End If
                    If rsFind!F320 <> "" Then
                        ComboDataSelect cmbProcessF320, rsFind!F320
                    End If
                    If rsFind!F321 <> "" Then
                        ComboDataSelect cmbProcessF321, rsFind!F321
                    End If
                    If rsFind!F322 <> "" Then
                        ComboDataSelect cmbProcessF322, rsFind!F322
                    End If
                    If rsFind!F323 <> "" Then
                        ComboDataSelect cmbProcessF323, rsFind!F323
                    End If
                    If rsFind!F324 <> "" Then
                        ComboDataSelect cmbProcessF324, rsFind!F324
                    End If
                    If rsFind!F325 <> "" Then
                        ComboDataSelect cmbProcessF325, rsFind!F325
                    End If
                    If rsFind!F326 <> "" Then
                        ComboDataSelect cmbProcessF326, rsFind!F326
                    End If
                    If rsFind!F327 <> "" Then
                        ComboDataSelect cmbProcessF327, rsFind!F327
                    End If
                    If rsFind!F328 <> "" Then
                        ComboDataSelect cmbProcessF328, rsFind!F328
                    End If
                    If rsFind!F329 <> "" Then
                        ComboDataSelect cmbProcessF329, rsFind!F329
                    End If
                    If rsFind!F330 <> "" Then
                        ComboDataSelect cmbProcessF330, rsFind!F330
                    End If
                    If rsFind!F331 <> "" Then
                        ComboDataSelect cmbProcessF331, rsFind!F331
                    End If
                    If rsFind!F332 <> "" Then
                        ComboDataSelect cmbProcessF332, rsFind!F332
                    End If
                    If rsFind!F333 <> "" Then
                        ComboDataSelect cmbProcessF333, rsFind!F333
                    End If

            Next
        End If
        rsFind.Close
            
            With GridLot
                Dim mkgs As Currency
                If Val(txtfinishqty.text) > 0 And Val(txtfinishqty2.text) > 0 Then mkgs = Round(txtfinishqty.text / txtfinishqty2.text, 3)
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
        End If
    End If
    If UCase(gEntrymode) = "DELETE" Then
            cmdSave.Caption = "Delete"
            gridprod.Enabled = False
            GridFinish.Enabled = False
            CmdAuthorise.Visible = False
    ElseIf gEntrymode = "PRINT" Then
        cmdSave.Enabled = False
    End If
End Function

Private Function BlankForm()
    txtsrl.text = ""
    txtParent.text = ""
    gridheading
End Function

Private Sub XButton5_Click()
        If cmbitemcode.text = "" Then
        cmbitemcode.SetFocus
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
        rsStock.Open "select * from " + mtempfileRM + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        rsStock.AddNew
    Else
        rsStock.CursorLocation = adUseClient
        rsStock.Open "select * from " + mtempfileRM + " where sno='" + txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
        If rsStock.EOF = True Then
            rsStock.Close
            rsStock.CursorLocation = adUseClient
            rsStock.Open "select * from " + mtempfileRM + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            rsStock.AddNew
        End If
    End If
    With rsStock
        Call NullValueChange(rsStock)
        !YearCode = gYearcode
        !MainType = "IV"
        !SubType = "WO"
        !Type = mtype
        !srl = msrl
        !Branch = gBranch
        !Sno = txtsno.text
        !Code = cmbitemcode.text
        !Qty = txtqty.text
        !Qty2 = txtqty2.text
        !Unit2 = "Pcs"
        !StockType = 1
        rsItemCode.MoveFirst
        rsItemCode.Find ("code='" + cmbitemcode.text + "'")
        If rsItemCode.EOF = False Then !unit = rsItemCode!unit
        Call allocation.SaveData(rsStock)
        .Update
        Call prodaddon.TempSaveData("IM", "WO", mtype, mprefix, msrl, txtsno.text, cmbitemcode.text)
    End With
    rsStock.Close
    Call griddataentrysetting("DataEntry - WorkOrder RM", " from " + mtempfileRM + " as a inner join itemmaster on itemmaster.code=a.code order by sno", gridprod)
    frameprod.Visible = False
    Call lockcontroltagwise(frmworkord, True, "")

End Sub

Private Sub txtqty2_nextsetfocus()
    txtNarr.SetFocus
End Sub

Private Sub txtQty2Rm_LostFocus()
    If Val(txtqtyRM.text) = 0 Then Call allocation.UnitConvertion(cmbitemcode.text, mtype, mprefix, msrl, txtsnoRM.text, txtqtyRM, txtQty2Rm, lblunitRM.Caption, "NOs", mTempAlloc, True)
End Sub
Private Sub txtqtyRM_LostFocus()
    If Val(txtQty2Rm.text) = 0 Then Call allocationRM.UnitConvertion(cmbitemcodeRm.text, mtype, mprefix, msrl, txtsnoRM.text, txtqtyRM, txtQty2Rm, lblunitRM.Caption, "Nos", mTempAlloc, True)
End Sub
Private Sub txtqty2_LostFocus()
    If Val(txtqty.text) = 0 Then Call allocation.UnitConvertion(cmbitemcode.text, mtype, mprefix, msrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, "NOs", mTempAlloc, True)
End Sub

Private Sub DeleteTransaction()
    Dim mDeleans As Integer
    mDeleans = MsgBox("Are you sure to Delete", vbYesNo)
    If mDeleans = vbYes Then
        'CnnDatabase.Execute "Update Stock set Pending=Qty - " _
        '    & " IsNull((Select sum(Qty) from Stock a where ChlnNumber=Stock.YearCode+Stock.Type+Stock.Prefix+Stock.Sno+Stock.Srl),0)" _
        '    & " where YearCode='" + Left(txtParentBatch.text, 11) + "' And Branch='" + gBranch + "' And Type='" + Mid(txtParentBatch.text, 12, 3) + "' And Prefix='" + Mid(txtParentBatch.text, 15, 8) + "' And Sno='" + Mid(txtParentBatch.text, 22, 5) + "' And Srl='" + Right(txtParentBatch.text, 6) + "'"
        DeleteData "WorkOrder", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "WorkOrderStk", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "WorkOrderProcess", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and Left(Srl,6)='" + gSrl + "'"
        DeleteData "AddonWo", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "Addon@D", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
    End If
    cmdExit_Click
End Sub

Private Sub XButton4RM_Click()
  If cmbitemcodeRm.text = "" Then
        MsgBox gSal + " Please select item code first", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    With FrmItemAddon
        .mItemCode = cmbitemcodeRm.text
        .mSno = txtsnoRM.text
        .mtype = gType
        .SetData
        .GetData
        .mQty = Val(txtqtyRM.text)
        .mqty2 = Val(txtQty2Rm.text)
        .mAllocStr = allocationRM.AllocationValue
        .mAllocWithUpdate = ""
        .Show vbModal
        If .mUpdateQty <> 0 Then txtqtyRM.text = .mUpdateQty
        If .mUpdateQty2 <> 0 Then txtQty2Rm.text = .mUpdateQty2
        If .mAllocWithUpdate <> "" Then allocationRM.SetAllocationValue .mAllocWithUpdate
    End With
End Sub

Private Sub XButton7_Click()
    If cmbitemcode.text = "" Then
        MsgBox gSal + " Please select item code first", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    With FrmItemAddon
        .mItemCode = cmbitemcode.text
        .mSno = txtsno.text
        .mtype = gType
        .SetData
        .GetData
        .mQty = Val(txtqty.text)
        .mqty2 = Val(txtqty2.text)
        .mAllocStr = allocation.AllocationValue
        .mAllocWithUpdate = ""
        .Show vbModal
        If .mUpdateQty <> 0 Then txtqty.text = .mUpdateQty
        If .mUpdateQty2 <> 0 Then txtqty2.text = .mUpdateQty2
        If .mAllocWithUpdate <> "" Then allocation.SetAllocationValue .mAllocWithUpdate
    End With

End Sub
Public Function ReadFileInf(ByVal xFile As String, xPath As String) As String
    If Dir(xPath + xFile, vbHidden) = "" Then Exit Function
    Open xPath + xFile For Input As #1
    On Error Resume Next    ' to avoid input past eof error
    Input #1, ReadFileInf
    On Error GoTo 0
    Close #1
End Function
