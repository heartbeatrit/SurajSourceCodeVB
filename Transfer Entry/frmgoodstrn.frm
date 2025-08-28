VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form frmgoodstrn 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9090
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13275
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9090
   ScaleWidth      =   13275
   Begin VB.Frame FrameProduct 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   8415
      Left            =   1920
      TabIndex        =   48
      Top             =   240
      Visible         =   0   'False
      Width           =   10335
      Begin VB.OptionButton OptRL 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "RL"
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   5040
         TabIndex        =   102
         Top             =   6720
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.CommandButton cmdRejected 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Transfer Rejected Material"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   6360
         Style           =   1  'Graphical
         TabIndex        =   71
         Tag             =   "Weight"
         Top             =   6720
         Visible         =   0   'False
         Width           =   3495
      End
      Begin VB.CommandButton CmdWeight 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Weight Import"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5400
         Style           =   1  'Graphical
         TabIndex        =   70
         Tag             =   "Weight"
         Top             =   2160
         Width           =   1695
      End
      Begin VB.CommandButton cmdbatch 
         Caption         =   ".."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   3650
         TabIndex        =   69
         Tag             =   "PROD"
         Top             =   3720
         Width           =   255
      End
      Begin VB.TextBox txtprodwonumber 
         Appearance      =   0  'Flat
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
         Left            =   1800
         TabIndex        =   68
         Tag             =   "PROD"
         Top             =   5400
         Width           =   4095
      End
      Begin VB.ComboBox cmbunit2 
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
         Left            =   5280
         TabIndex        =   67
         Tag             =   "PROD"
         Top             =   4320
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   1800
         TabIndex        =   61
         Top             =   3600
         Width           =   8295
         Begin VB.TextBox txtbatch 
            Appearance      =   0  'Flat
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
            Left            =   0
            TabIndex        =   62
            Tag             =   "PROD"
            Top             =   0
            Width           =   1815
         End
         Begin VB.PictureBox dateexpiry123444 
            BackColor       =   &H000000FF&
            Height          =   1000
            Left            =   0
            ScaleHeight     =   945
            ScaleWidth      =   945
            TabIndex        =   63
            Top             =   0
            Width           =   1000
         End
         Begin SSLProd.datecontrol datemfg 
            Height          =   315
            Left            =   3360
            TabIndex        =   64
            Tag             =   "PROD"
            Top             =   0
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
         End
         Begin SSLProd.datecontrol dateexpiry 
            Height          =   315
            Left            =   6480
            TabIndex        =   101
            Tag             =   "PROD"
            Top             =   0
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
         End
         Begin VB.Label Label17 
            BackStyle       =   0  'Transparent
            Caption         =   "Expiry Date"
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
            Left            =   5280
            TabIndex        =   66
            Top             =   0
            Width           =   1575
         End
         Begin VB.Label Label16 
            BackStyle       =   0  'Transparent
            Caption         =   "Mfg. Date"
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
            Left            =   2280
            TabIndex        =   65
            Top             =   0
            Width           =   1335
         End
      End
      Begin VB.CommandButton cmdprodaddon 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Products Addon"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   60
         Tag             =   "PROD"
         Top             =   7680
         Width           =   1215
      End
      Begin VB.TextBox txtsno 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   1800
         TabIndex        =   59
         Tag             =   "PROD"
         Top             =   240
         Width           =   735
      End
      Begin VB.ComboBox cmbgodown 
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
         Left            =   1800
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   58
         Tag             =   "PROD"
         Top             =   1800
         Width           =   3255
      End
      Begin VB.CommandButton cmddiscard 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Discard"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   9120
         Picture         =   "frmgoodstrn.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   57
         Tag             =   "SAVE"
         Top             =   7680
         Width           =   975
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
         Left            =   1800
         Sorted          =   -1  'True
         TabIndex        =   56
         Tag             =   "PROD"
         Top             =   840
         Width           =   2655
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
         Left            =   1800
         Sorted          =   -1  'True
         TabIndex        =   55
         Tag             =   "PROD"
         Top             =   1320
         Width           =   5415
      End
      Begin VB.TextBox txtprodnarr 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   1800
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   54
         Tag             =   "PROD"
         Top             =   5880
         Width           =   6735
      End
      Begin VB.ComboBox cmbissuedby 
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
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   53
         Tag             =   "PROD"
         Top             =   2880
         Width           =   3255
      End
      Begin VB.ComboBox cmbgodownto 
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
         Left            =   1800
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   52
         Tag             =   "PROD"
         Top             =   2280
         Width           =   3255
      End
      Begin VB.ComboBox cmbissuedto 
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
         Left            =   6120
         Style           =   2  'Dropdown List
         TabIndex        =   51
         Tag             =   "PROD"
         Top             =   2880
         Width           =   3615
      End
      Begin VB.TextBox txtProdIndent 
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
         Height          =   375
         Left            =   7200
         TabIndex        =   50
         Top             =   5400
         Width           =   2895
      End
      Begin VB.CommandButton cmdaccept 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Accept"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   8040
         Picture         =   "frmgoodstrn.frx":020A
         Style           =   1  'Graphical
         TabIndex        =   49
         Tag             =   "SAVE"
         Top             =   7680
         Width           =   975
      End
      Begin SSLProd.allocation allocation 
         Height          =   1815
         Left            =   7440
         TabIndex        =   72
         Top             =   600
         Width           =   2655
         _ExtentX        =   4471
         _ExtentY        =   3413
      End
      Begin SSLProd.numtxt txtamt 
         Height          =   375
         Left            =   7200
         TabIndex        =   73
         Tag             =   "PROD"
         Top             =   4800
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtper 
         Height          =   375
         Left            =   4680
         TabIndex        =   74
         Tag             =   "PROD"
         Top             =   4800
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtrate 
         Height          =   375
         Left            =   1800
         TabIndex        =   75
         Tag             =   "PROD"
         Top             =   4800
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtqty2 
         Height          =   375
         Left            =   7200
         TabIndex        =   76
         Tag             =   "PROD"
         Top             =   4320
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtconverter 
         Height          =   375
         Left            =   4200
         TabIndex        =   77
         Tag             =   "PROD"
         Top             =   4320
         Visible         =   0   'False
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtqty 
         Height          =   375
         Left            =   1800
         TabIndex        =   78
         Tag             =   "PROD"
         Top             =   4320
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin VB.Shape Shape3 
         BackColor       =   &H00C0C0C0&
         BorderColor     =   &H00000000&
         Height          =   8415
         Left            =   0
         Top             =   0
         Width           =   10335
      End
      Begin VB.Label Label33 
         BackStyle       =   0  'Transparent
         Caption         =   "Ind No."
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
         Left            =   6360
         TabIndex        =   100
         Top             =   5400
         Width           =   615
      End
      Begin VB.Label lblCycleHeading 
         BackStyle       =   0  'Transparent
         Caption         =   "Current Process Cycle"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1800
         TabIndex        =   99
         Top             =   6720
         Width           =   2535
      End
      Begin VB.Label lblCycle 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   12
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4080
         TabIndex        =   98
         Top             =   6720
         Width           =   615
      End
      Begin VB.Label lblunit 
         BackStyle       =   0  'Transparent
         Caption         =   ".."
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
         TabIndex        =   97
         Top             =   4320
         Width           =   735
      End
      Begin VB.Label Label26 
         BackStyle       =   0  'Transparent
         Caption         =   "Serial No."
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
         TabIndex        =   96
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Product"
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
         TabIndex        =   95
         Top             =   840
         Width           =   1575
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Name"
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
         TabIndex        =   94
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "From Store"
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
         TabIndex        =   93
         Top             =   1800
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Batch"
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
         TabIndex        =   92
         Top             =   3600
         Width           =   1335
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Quantity"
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
         TabIndex        =   91
         Top             =   4320
         Width           =   1335
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Rate"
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
         TabIndex        =   90
         Top             =   4800
         Width           =   1455
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Narration"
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
         TabIndex        =   89
         Top             =   5880
         Width           =   1095
      End
      Begin VB.Label lblTo 
         BackStyle       =   0  'Transparent
         Caption         =   "To "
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
         TabIndex        =   88
         Top             =   2280
         Width           =   1575
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Issue By"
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
         TabIndex        =   87
         Top             =   2880
         Width           =   1215
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Allocation"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7440
         TabIndex        =   86
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label30 
         BackStyle       =   0  'Transparent
         Caption         =   "Per"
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
         Left            =   3960
         TabIndex        =   85
         Top             =   4800
         Width           =   855
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "W.O.Number"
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
         TabIndex        =   84
         Top             =   5400
         Width           =   1335
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Value"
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
         Left            =   6360
         TabIndex        =   83
         Top             =   4800
         Width           =   1215
      End
      Begin VB.Label labelqty 
         BackStyle       =   0  'Transparent
         Caption         =   "Qty 2"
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
         Left            =   6600
         TabIndex        =   82
         Top             =   4320
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label lblstock 
         BackStyle       =   0  'Transparent
         Caption         =   "...."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   5640
         TabIndex        =   81
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Cl.Stock"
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
         Left            =   4440
         TabIndex        =   80
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label32 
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
         Height          =   375
         Left            =   5520
         TabIndex        =   79
         Top             =   2880
         Width           =   1455
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   10320
         Y1              =   7515
         Y2              =   7515
      End
   End
   Begin VB.TextBox txtquickprod 
      Appearance      =   0  'Flat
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
      Left            =   6120
      TabIndex        =   46
      Text            =   "Text1"
      Top             =   2160
      Width           =   1575
   End
   Begin VB.ComboBox cmbPrinter 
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
      Left            =   10560
      Style           =   2  'Dropdown List
      TabIndex        =   44
      Top             =   1680
      Width           =   2415
   End
   Begin SSLProd.printdoc PrintDoc 
      Height          =   3735
      Left            =   8280
      TabIndex        =   43
      Top             =   5040
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   6588
   End
   Begin VB.ComboBox cmbDesign 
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
      Left            =   6120
      Style           =   2  'Dropdown List
      TabIndex        =   41
      Top             =   1680
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.TextBox txtIndent 
      Appearance      =   0  'Flat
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
      Left            =   9120
      TabIndex        =   39
      Top             =   720
      Width           =   1215
   End
   Begin VB.ComboBox cmbToGodown 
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
      Left            =   6120
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   37
      Tag             =   "PROD"
      Top             =   1200
      Width           =   4215
   End
   Begin VB.TextBox txtWoNumber 
      Appearance      =   0  'Flat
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
      Left            =   6120
      TabIndex        =   34
      Text            =   "Text1"
      Top             =   720
      Width           =   1575
   End
   Begin VB.TextBox txtBatchSel 
      Appearance      =   0  'Flat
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
      Left            =   11640
      TabIndex        =   33
      Top             =   720
      Width           =   1335
   End
   Begin VB.TextBox Text5 
      Height          =   285
      Left            =   14040
      TabIndex        =   32
      Text            =   "Text5"
      Top             =   720
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox Text4 
      Height          =   285
      Left            =   14040
      TabIndex        =   31
      Text            =   "Text4"
      Top             =   2160
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Left            =   14040
      TabIndex        =   30
      Text            =   "Text3"
      Top             =   1080
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   14040
      TabIndex        =   29
      Text            =   "Text2"
      Top             =   1440
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   14040
      TabIndex        =   28
      Text            =   "Text1"
      Top             =   1680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Frame framefooter 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   570
      Left            =   0
      TabIndex        =   16
      Top             =   8550
      Width           =   13300
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   9960
         TabIndex        =   17
         Top             =   50
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "frmgoodstrn.frx":064C
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2491010
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12165
         TabIndex        =   18
         Top             =   50
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "frmgoodstrn.frx":0BA6
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2491010
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   11040
         TabIndex        =   19
         Top             =   45
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "frmgoodstrn.frx":1100
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2491010
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   11040
         TabIndex        =   20
         Top             =   15
         Visible         =   0   'False
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "frmgoodstrn.frx":165A
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2491010
      End
      Begin XButtons.XButton cmdaddon 
         Height          =   420
         Left            =   50
         TabIndex        =   21
         Top             =   50
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   741
         ForeColor       =   0
         Caption         =   "&AddOn"
         Picture         =   "frmgoodstrn.frx":1BB4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2491010
      End
      Begin VB.Shape Shape5 
         Height          =   615
         Left            =   0
         Top             =   0
         Width           =   13335
      End
   End
   Begin VB.ComboBox cmbshift 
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
      ItemData        =   "frmgoodstrn.frx":474E
      Left            =   11640
      List            =   "frmgoodstrn.frx":475B
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   1200
      Width           =   1335
   End
   Begin SSLProd.addon prodaddon 
      Height          =   5055
      Left            =   11880
      TabIndex        =   10
      Top             =   4920
      Visible         =   0   'False
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   8916
   End
   Begin SSLProd.addon Addon 
      Height          =   5055
      Left            =   11400
      TabIndex        =   9
      Top             =   2760
      Visible         =   0   'False
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   8916
   End
   Begin VB.TextBox txtsrl 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   350
      Left            =   1800
      TabIndex        =   6
      Text            =   "Text2"
      Top             =   1200
      Width           =   1575
   End
   Begin VB.CommandButton cmdprodadd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&New Entry"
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
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   7320
      Width           =   1095
   End
   Begin VB.CommandButton cmdprodchange 
      BackColor       =   &H00FFFFFF&
      Caption         =   "C&hange"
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
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   7320
      Width           =   1095
   End
   Begin VB.CommandButton cmdproddelete 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Delete"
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
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   7320
      Width           =   1095
   End
   Begin VB.CommandButton cmdaddon1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Addon"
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
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   7800
      Visible         =   0   'False
      Width           =   735
   End
   Begin SSLProd.datecontrol DateDoc 
      Height          =   375
      Left            =   1800
      TabIndex        =   1
      Top             =   720
      Width           =   1695
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridproduct 
      Height          =   4575
      Left            =   240
      TabIndex        =   5
      Top             =   2640
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   8070
      _Version        =   393216
      RowHeightMin    =   400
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
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton cmdexit 
      Height          =   400
      Left            =   12900
      TabIndex        =   14
      Top             =   14
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "frmgoodstrn.frx":4768
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2559438
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Quick Product"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4320
      TabIndex        =   47
      Top             =   2160
      Width           =   1695
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Printer"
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
      Left            =   9480
      TabIndex        =   45
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Label lblDesign 
      BackStyle       =   0  'Transparent
      Caption         =   "Barcode Design"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4320
      TabIndex        =   42
      Top             =   1680
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Label Label31 
      BackStyle       =   0  'Transparent
      Caption         =   "Indent"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8160
      TabIndex        =   40
      Top             =   720
      Width           =   975
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "To Store"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4320
      TabIndex        =   38
      Top             =   1200
      Width           =   1695
   End
   Begin VB.Label Label28 
      BackStyle       =   0  'Transparent
      Caption         =   "Work Order No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4320
      TabIndex        =   36
      Top             =   720
      Width           =   2175
   End
   Begin VB.Label Label27 
      BackStyle       =   0  'Transparent
      Caption         =   "Batch"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10680
      TabIndex        =   35
      Top             =   720
      Width           =   1095
   End
   Begin VB.Label Label23 
      BackStyle       =   0  'Transparent
      Caption         =   "Label23"
      Height          =   375
      Left            =   13800
      TabIndex        =   27
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label22 
      BackStyle       =   0  'Transparent
      Caption         =   "Label22"
      Height          =   375
      Left            =   13920
      TabIndex        =   26
      Top             =   360
      Width           =   495
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Label21"
      Height          =   375
      Left            =   13800
      TabIndex        =   25
      Top             =   360
      Width           =   615
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Label20"
      Height          =   255
      Left            =   13800
      TabIndex        =   24
      Top             =   480
      Width           =   615
   End
   Begin VB.Label Label19 
      BackStyle       =   0  'Transparent
      Caption         =   "Label19"
      Height          =   255
      Left            =   13920
      TabIndex        =   23
      Top             =   480
      Width           =   615
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Label12"
      Height          =   375
      Left            =   13800
      TabIndex        =   22
      Top             =   480
      Width           =   735
   End
   Begin VB.Label lblheading 
      BackStyle       =   0  'Transparent
      Caption         =   "Goods Transfer Note"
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
      TabIndex        =   13
      Top             =   120
      Width           =   8895
   End
   Begin VB.Label lblentrymode 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Label25"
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
      Height          =   255
      Left            =   9480
      TabIndex        =   15
      Top             =   120
      Width           =   3015
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   13335
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Shift"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10680
      TabIndex        =   11
      Top             =   1200
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Doc. Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   8
      Top             =   720
      Width           =   1935
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Doc.No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   7
      Top             =   1200
      Width           =   1935
   End
End
Attribute VB_Name = "frmgoodstrn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mvauto As Boolean
    Public mInd As String
    Public mUnit2Rit As String
    Public mYearCode As String
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    Public Entrymode As String
    Public mIndentNo As String
    Dim msqlstr As String
    Dim rsStock As New ADODB.Recordset
    Dim rsItemCode As New ADODB.Recordset
    Dim rsAllocation As New ADODB.Recordset
    Dim rsAddon As New ADODB.Recordset
    Dim entrymodep As String
    Dim mRow As Integer
    Dim mRowSel As Integer, mColSel As Integer
    Dim mSno As String
    Dim i As Integer
    Dim x As Integer
    Dim mx As Integer
    Dim mGodown As String
    Dim mDefGodown As String, mDefGodownTo As String
    Dim mLastQuality As String
    Dim mLastItemcode As String
    Dim mLastQty As Currency, mItemCode As String
    Dim mTempStock As String, mTempAlloc As String
    Dim mDefaultStore As String, mDefaultStoreTo As String, mLockProcess As Boolean
    Dim mNegStock As String * 1
    'Printing
    Dim mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency, mtable As String
    Dim mTableStk As String, mBatch As String, mWONo As String
    Public mTempItemAddon As String, mtempaddon As String
    'Private Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long

Private Sub addon_addonaccept()
    addon.Visible = False
End Sub

Private Sub cmbgodown_LostFocus()
    lblstock.Caption = GetStock(cmbitemcode.text, cmbgodown.text, "")
End Sub

Private Sub cmbitemcode_Change()
    If txtbatch.text <> "" Then Exit Sub
End Sub

Private Sub cmbitemcode_Click()
    FrmItemAddon.mItemCode = cmbitemcode.text
    FrmItemAddon.mSno = txtsno.text
    FrmItemAddon.SetData
    If txtbatch.text <> "" Then Exit Sub
End Sub

Private Sub cmbitemcode_LostFocus()
    FrmItemAddon.mItemCode = cmbitemcode.text
    FrmItemAddon.mSno = txtsno.text
    FrmItemAddon.SetData
    
    lblstock.Caption = GetStock(cmbitemcode.text, cmbgodown.text, "")
    Dim mFindSecond As String
    mFindSecond = FindValue("select unit1code from unitconversion where code='" + cmbitemcode.text + "'")
    If mFindSecond <> "" Then
        Call comboboxaddfromdata(cmbunit2, "select unit1code from unitconversion where code='" + cmbitemcode.text + "'", "unit1code")
        ComboDataSelect cmbunit2, mUnit2Rit
        txtconverter.Visible = True
        txtqty2.Visible = True
        labelqty.Visible = True
        cmbunit2.Visible = True
        cmbunit2.Locked = True
        cmbunit2.Enabled = False
        cmbunit2.ListIndex = 0
    Else
        txtconverter.Visible = False
        txtqty2.Visible = False
        labelqty.Visible = False
        cmbunit2.Visible = False
    End If
End Sub

Private Sub cmbunit2_KeyPress(KeyAscii As Integer)
    cmbunit2.text = ""
End Sub

Private Sub cmdaddon_Click()
    FrmAddon.Top = (frmgoodstrn.Height - FrmAddon.Height) / 2
    FrmAddon.Left = (frmgoodstrn.Width - FrmAddon.Width) / 2
    'Addon.mSno = txtsno.text
    FrmAddon.Visible = True
    
End Sub

Private Sub cmdBatch_Click()
    If cmbitemcode.text = "" Then Exit Sub
    mGodown = FindValue("Select IsNull(Code,'') from Stores where name='" + cmbgodown.text + "'")
    If mGodown = "" Then
        MsgBox "Store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    With frmpickdata
        .Tag = "Batch"
        '.mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Store='" + mDefaultStore + "' And NotinStock=0 And Left(WONumber,19)='" + Left(txtwonumber.text, 19) + "' And Right(WONumber,6)='" + Right(txtwonumber.text, 6) + "'  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " Group By Batch,ExpDate,MfgDate,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
        .mRepStr = "Select Batch,Sum(Qty) as Qty,Sum(Qty2) as Qty2 from Stock where Code='" + cmbitemcode.text + "' and Store='" + mGodown + "' And NotinStock=0 Group By Batch  Having(Sum(Qty))>0 Order by Batch"
        '.mRepStr = "Select Batch,Sum(round(Qty,2)) as Qty,Sum(round(Qty2,2)) as Qty2,Store from Stock where Left(Authorise,1)='A' And NotinStock=0 And Batch <>'' Group By Batch,Store  Having(Sum(Qty))>0 Order by Batch"
        .mMultiSelect = False
        .lblheading.Caption = "Pick from Work Order"
        .Show vbModal
        If .Tag <> "" Then
            txtbatch.text = .Tag
            txtqty.GetData .mQty
            txtqty2.GetData .mqty2
            'ComboDataSelect cmbgodown, FindValue("Select Name From Stores Where Code = '" + .mStore + "' And Branch = '" + gBranch + "'")
        End If
    End With
    Unload frmpickdata
End Sub



Private Sub cmdcancel_Click()
    txtWonumber.text = ""
End Sub

Private Sub cmddelete_Click()
    Dim mDeleans As Integer
    mDeleans = MsgBox("Are you sure to Delete", vbYesNo)
    If mDeleans = vbYes Then
        msqlstr = "Update IndentStk set Pending=Pending+" _
            & " IsNull((Select Sum(Qty) From " + mTempStock + " Where IndNumber=IndentStk.YearCode+IndentStk.Type+IndentStk.Prefix+IndentStk.Sno+IndentStk.Srl And Qty>0),0)" _
            & " Where YearCode+Type+Prefix+Sno+Srl in (Select IndNumber From " + mTempStock + " Where Qty>0 and Ltrim(Rtrim(IndNumber))<>'') And Qty>0 "
        CnnDatabase.Execute msqlstr
        With CnnDatabase
            .BeginTrans
            .Execute "delete from stock where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
            .Execute "delete from [addon@d] where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
            .Execute "delete from HPCRLabour where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
            .Execute "delete from addongt where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
            .CommitTrans
        End With
    End If
    cmdexit_Click
End Sub

Private Sub cmdprint_Click()
    If gCompany = "PARIKH" And cmbPrinter.ListIndex <> -1 Then
        Dim rsInvent As New ADODB.Recordset
        rsInvent.CursorLocation = adUseClient
        rsInvent.Open "Select * from " + mTempStock + " where Qty<0", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsInvent.EOF = False Then
            rsInvent.MoveFirst
            Do While rsInvent.EOF = False
                mSno = rsInvent!sno
                ParikhBarCodePrint
                rsInvent.MoveNext
            Loop
        End If
        rsInvent.Close
    Else
        printdoc.getdesigndata gSubtype
        printdoc.Top = (Me.Height - printdoc.Height) / 2
        printdoc.Left = (Me.Width - printdoc.Width) / 2
        printdoc.Visible = True
    End If
End Sub

Private Sub cmdprodaddon_Click()
    'prodaddon.Top = (frmgoodstrn.Height - prodaddon.Height) / 2
    'prodaddon.Left = (frmgoodstrn.Width - prodaddon.Width) / 2
    'prodaddon.mSno = txtsno.text
    'prodaddon.Visible = True
    'prodaddon.getfirstrow
    With FrmItemAddon
        .mItemCode = cmbitemcode.text
        .mSno = txtsno.text
        .SetData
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

Private Sub cmdprodchange_Click()
    mRowSel = gridproduct.RowSel
    mSno = gridproduct.TextMatrix(mRowSel, 1)
    'txtbatch.Locked = True
    If mSno = "" Then Exit Sub
    Set rsStock = Nothing
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from " + mTempStock + " where sno='" + mSno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        entrymodep = "Edit"
        Dim mFromGodown As String
        Dim mToGodown As String
        
        mFromGodown = FindValue("select name from stores where code='" + rsStock!Store + "' and branch='" + gBranch + "'")
        mToGodown = FindValue("select name from stores where code='" + rsStock!Party + "' and branch='" + gBranch + "'")
         
        cmbitemcode.text = rsStock!Code
        Call allocation.GetData(cmbitemcode.text)
        cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbitemcode.text + "'")
        cmbitemcode_LostFocus
        cmbitemcode.Locked = True
        txtsno.text = rsStock!sno
        cmbgodown.text = mFromGodown
        If mToGodown = "" Then
            
        Else
            ComboDataSelect cmbgodownto, mToGodown
        End If
        Call txtqty.GetData(Abs(rsStock!Qty))
        Call txtqty2.GetData(Abs(rsStock!Qty2))
        Call txtamt.GetData(rsStock!Amt)
        lblunit.Caption = rsStock!Unit
        If Trim(rsStock!Unit2) <> "" Then ComboDataSelect cmbunit2, rsStock!Unit2
        If rsStock!Unit2 <> "" Then cmbunit2.Locked = True And cmbunit2.Enabled = False
        ComboDataSelect cmbunit2, rsStock!Unit2
        Call txtrate.GetData(rsStock!Rate)
        Call txtper.GetData(rsStock!rateper)
        txtprodnarr.text = rsStock!Narr
        'Call datemfg.getdate(rsStock!mfgdate)
       ' Call dateexpiry.getdate(rsStock!ExpDate)
       ' Call DateDoc.getdate(rsStock!Chlndate)
        txtprodwonumber.text = rsStock!Wonumber
        
        Call allocation.editdata(rsStock)
        txtbatch.text = rsStock!Batch
        txtProdIndent.text = rsStock!IndNumber
        txtProdIndent.Locked = True
        FrameProduct.Top = (frmgoodstrn.Height - FrameProduct.Height) / 2
        FrameProduct.Left = (frmgoodstrn.Width - FrameProduct.Width) / 2
        FrameProduct.Visible = True
        If gCompany = "PARIKH" Then cmdbatch.Enabled = False
        lblstock.Caption = GetStock(cmbitemcode.text, "", rsStock!Store, allocation.AllocationString)
        ComboDataSelect cmbunit2, rsStock!Unit2
    End If
    rsStock.Close
End Sub

Private Sub cmdsurajdet_Click()

End Sub

Private Sub cmdProdDelete_Click()
    mSno = gridproduct.TextMatrix(gridproduct.RowSel, 1)
    mBatch = FindValue("Select Batch From " + mTempStock + " Where Sno = '" + mSno + "'")
    DeleteData mTempStock, "", "Batch = '" + mBatch + "'"
    Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
End Sub

Private Sub cmdRejected_Click()
    If UCase(gCompany) = "SURAJ" Then Exit Sub
    Dim mToGodown As String
    mGodown = FindValue("Select IsNull(Code,'') from stores where Name='" + cmbgodown.text + "' and Branch='" + gBranch + "'")
    mToGodown = FindValue("Select IsNull(Code,'') from stores where Name='" + cmbToGodown.text + "' and Branch='" + gBranch + "'")
    
    If mGodown = "" Or mToGodown = "" Then Exit Sub
    
    Dim rsStk As New ADODB.Recordset
    
    With frmpickdata
        .mRepStr = "Select S.YearCode+S.Type+S.Prefix+S.Sno+S.Srl as LinkField,S.Type," _
            & " S.Srl as [Doc.No.],S.Sno as [Sno],Convert(Varchar(10),S.DocDate,103) as [Doc.Date]," _
            & " I.Name as [Item Name], S.Pending as [Pending]" _
            & " From Stock S" _
            & " Inner Join ItemMaster I on I.Code=S.Code" _
            & " Where S.Branch='" + gBranch + "' And S.WasteFlag='W' and S.Qty2>0" _
            & " And S.Store='" + mGodown + "' And S.Pending>0" _
            & " And WoNumber='" + txtprodwonumber.text + "' order by S.DocDate"
        .Tag = "WasteTransfer"
        .mMultiSelect = True
        .Show vbModal
        If .Tag <> "" Then
            Dim n As Integer
            OpenRsView rsStk, "Stock", "YearCode+Type+Prefix+Sno+Srl in (" + .Tag + ")", , "Code,Pending,Qty,Amt,Unit,Unit2,PerUnit,Batch,Mfgdate,ExpDate,ChlnDate,YearCode,Type,Prefix,Srl,Sno"
            If rsStk.EOF = False Then
                OpenRsAdd rsStock, mTempStock, ""
                mSno = "00000"
                rsStk.MoveFirst
                Do While rsStk.EOF = False
                    For i = 1 To 2
                        mSno = FindSno(mSno)
                        rsStock.AddNew
                        Call NullValueChange(rsStock)
                        rsStock!Yearcode = gYearcode
                        rsStock!MainType = "IV"
                        rsStock!SubType = "GT"
                        rsStock!Type = mtype
                        rsStock!Prefix = mprefix
                        rsStock!srl = msrl
                        rsStock!Branch = gBranch
                        rsStock!Code = rsStk!Code
                        rsStock!Shift = Val(cmbshift.text)
                        rsStock!CurrName = "INR"
                        rsStock!CurrRate = 1
                        If i = 1 Then
                            rsStock!sno = mSno
                            rsStock!Party = mToGodown
                            rsStock!Store = mGodown
                            rsStock!Qty = rsStk!Qty * -1
                            rsStock!Qty2 = rsStk!Pending * -1
                            rsStock!Amt = rsStk!Amt
                            rsStock!agreementnumber = "{"
                        Else
                            rsStock!Party = mGodown
                            rsStock!sno = mSno
                            rsStock!Store = mToGodown
                            rsStock!Qty = rsStk!Qty
                            rsStock!Qty2 = rsStk!Pending
                            rsStock!Amt = 0
                            rsStock!agreementnumber = "}"
                            rsStock!Pending = rsStk!Pending
                        End If
                        rsStock!WasteFlag = "W"
                        rsStock!Unit = rsStk!Unit
                        rsStock!PerUnit = rsStk!PerUnit
                        rsStock!rateper = txtper.text
                        rsStock!notinstock = 0
                        rsStock!zQty = rsStk!Qty
                        rsStock!Batch = rsStk!Batch
                        rsStock!mfgdate = rsStk!mfgdate
                        rsStock!ExpDate = rsStk!ExpDate
                        rsStock!Chlndate = rsStk!Chlndate
                        ''.Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
                        rsStock!taxable = 0
                        ''.Fields("unit2") = IIf(lblunit2.Visible = True, lblunit2.Caption, "")
                        
                        rsStock!authorise = "A01"
                        rsStock!authids = gUser
                        rsStock!prodate = DateDoc.mDocDate
                        rsStock!hwserial = gHWSerial
                        rsStock!hwserial2 = gHWSerial2
                        rsStock!cancelled = 0
                        rsStock!FirstSNo = IIf(mRowSel = 1, 1, 0)
                        rsStock!Wonumber = txtWonumber.text
                        rsStock!QCDone = 1
                        rsStock!ProcessStage = Val(lblCycle.Caption)
                        rsStock!IssueNo = rsStk!Yearcode + rsStk!Type + rsStk!Prefix + rsStk!sno + rsStk!srl
                        
                        For n = 0 To rsStock.Fields.Count - 1
                            If UCase(Mid(rsStock.Fields(n).Name, 1, 1)) = "X" Then
                                For x = 0 To rsStk.Fields.Count - 1
                                    If UCase(rsStk.Fields(x).Name) = UCase(rsStock.Fields(n).Name) Then
                                       rsStock.Fields(i).Value = rsStk.Fields(x).Value
                                    End If
                                Next
                            End If
                        Next
                        
                        rsStock.Update
                    Next
                    rsStk.MoveNext
                Loop
                rsStock.Close
            End If
            rsStk.Close
            FrameProduct.Visible = False
            Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
            Call lockcontroltagwise(frmgoodstrn, True, "")
        End If
    End With
    Unload frmpickdata
End Sub

Private Sub datedoc_nextsetfocus()
    DateDoc.GetmDate
    If CheckPeriodLock(mtype, Format(DateDoc.mDate, "dd-mmm-yyyy")) = True Then
        DateDoc.datesetfocus
        Exit Sub
    End If
End Sub

Private Sub DateDoc_Validate(Cancel As Boolean)
    DateDoc.GetmDate
    If CheckPeriodLock(mtype, Format(DateDoc.mDate, "dd-mmm-yyyy")) = True Then
        DateDoc.datesetfocus
        Exit Sub
    End If
End Sub

Private Sub Form_Load()
    frmmain.MousePointer = vbHourglass
    mtype = gType
    mYearCode = gYearcode
    
    
    
    Entrymode = gEntrymode
    If gEntrymode <> "Add" Then
        msrl = gSrl
        mprefix = gPrefix
    End If
    
    Dim mToStore As String
    mToStore = GetToStoreCode(mtype)
    
    formcenter Me
    
    Call DateDoc.getdate(Date)
    Call dateexpiry.getdate(Date)
    Call datemfg.getdate(Date)
    DateDoc.periodcheck = ""
    Call comboboxaddfromdata(cmbgodown, "select name from stores where branch='" + gBranch + "' order by name", "name")
    Call comboboxaddfromdata(cmbgodownto, "select name from stores where branch='" + gBranch + "' " + IIf(mToStore <> "", " And Code in (" + mToStore + ")", "") + "   order by name", "name")
    Call comboboxaddfromdata(cmbitemcode, "select code from itemmaster where flag='L' order by code", "code")
    Call comboboxaddfromdata(cmbitemname, "select name from itemmaster where flag='L' order by name", "name")
    Call comboboxaddfromdata(cmbissuedby, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
    Call comboboxaddfromdata(cmbissuedto, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
    Call comboboxaddfromdata(cmbToGodown, "select name from stores where branch='" + gBranch + "' " + IIf(mToStore <> "", " And Code in (" + mToStore + ")", "") + " order by name", "name")
    
    If cmbToGodown.ListCount > 0 Then cmbToGodown.ListIndex = 0
    
    Call txtboxtextblank(frmgoodstrn)
    Call griddataentryheadingset("DataEntry - Goods Transfer", gridproduct)
    Call addon.variabledefine(gYearcode, "MP", mtype, mprefix, msrl)
    Call addon.GetData("MP", mtype)
    cmbshift.ListIndex = 0
    
    defvartrtype
    mLastItemcode = ""
    mTempStock = TempFileCreate("stock", "")
    mTempItemAddon = TempFileCreate("Addon@D", "")
    
    mtempaddon = TempFileCreate("AddonGT", "")
    mTempAlloc = tempfileallocation
    
    If gCompany = "PARIKH" Then
        lblDesign.Visible = True
        cmbDesign.Visible = True
        comboboxaddfromdata cmbDesign, "Select Distinct Code from " + gnTfatSet + ".Dbo.TfatFormats where subtype='MP' order by code", "Code"
        cmbDesign.ListIndex = -1
        lblCycleHeading.Visible = False
        lblCycle.Visible = False
    End If
    
    DateDoc.periodcheck = "YES"
    
    If UCase(Entrymode) <> "ADD" Then GetDataEdit
    
    frmmain.MousePointer = vbDefault
    cmbshift.ListIndex = 0
    
    If UCase(gCompany) <> "SURAJ" Then cmdRejected.Visible = False
        
    Dim mPrinter As Printer
    For Each mPrinter In Printers
        cmbPrinter.AddItem mPrinter.DeviceName
    Next
    
    Load FrmItemAddon
    FrmItemAddon.mtempaddon = mTempItemAddon
    FrmItemAddon.msubtype = gSubtype
    FrmItemAddon.mtype = gType
    Load FrmAddon
End Sub

Private Sub Form_Activate()
    DateDoc.datesetfocus
End Sub
Private Sub allocation_nextsetfocus()
    txtqty.SetFocus
End Sub
Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If FindValue("Select IsNull(Code,'') from ItemMaster where Code='" + cmbitemcode.text + "'") = cmbitemcode.text Then
            If entrymodep = "Add" Then
                FrmItemAddon.mItemCode = cmbitemcode.text
                FrmItemAddon.mSno = txtsno.text
                FrmItemAddon.SetData
                cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbitemcode.text + "'")
                Call allocation.GetData(cmbitemcode.text)
                allocation.GetFirstRow
            End If
        End If
    End If
End Sub
Private Sub cmdaccept_Click()
    If cmbitemcode.text = "" Then
        cmbitemcode.SetFocus
        Exit Sub
    End If
    
    If cmbitemname.text = "" Then
        cmbitemname.SetFocus
        Exit Sub
    End If
    
    If cmbgodown.text = "" Then
        cmbgodown.SetFocus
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
    
    If cmbgodownto.text = "" Or cmbgodown.text = "" Then
        MsgBox "Dear " + gUser + ", Godown from or Godown To not accpeted blank", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If FrmItemAddon.CheckValidations() = False Then Exit Sub
    
    allocation.CheckBlankGrid
    If allocation.mblankgrid = True Then
        MsgBox "Dear User, Allocation not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If gCompany <> "SURAJ" Then
        If txtbatch.text <> "" Then
            If FindValue("Select IsNull(Code,'') From Stock where Code='" + cmbitemcode.text + "' And Batch='" + txtbatch.text + "'") <> cmbitemcode.text Then
                MsgBox "Entered batch not match this product code", vbOKOnly + vbInformation
                Exit Sub
            End If
        End If
    End If
    
    'If gHWSerial = "SPL079" Then
        'If txtProdIndent.text = "" Then
            If txtprodwonumber.text = "" Then
                MsgBox "Dear User, Blank work order no. not accepted", vbOKOnly + vbInformation
                Exit Sub
            End If
        'End If
    'End If
    
    If gCompany = "PARIKH" Or gCompany = "KNACK" Or gCompany = "SURAJ" Then
        If Trim(txtbatch.text) = "" Then
            If gCompany = "SURAJ" Then
                MsgBox "Heat No. not entered", vbOKOnly + vbInformation
            Else
                MsgBox "Batch No. not entered", vbOKOnly + vbInformation
            End If
            Exit Sub
        End If
    End If
'
    Dim mToGodown As String
    mToGodown = FindValue("Select IsNull(Code,'') from stores where Name='" + cmbToGodown.text + "' and Branch='" + gBranch + "'")
    
    If gCompany = "SURAJ" And txtWonumber.text <> "" Then
        Dim mFindDoc As String
        mFindDoc = FindValue("Select IsNull(Type+Srl ,'') from Stock where WoNumber='" + txtprodwonumber.text + "' and ProcessStage=" + CStr(Val(lblCycle.Caption)) + " and Store='" + mToGodown + "'")
        If mFindDoc <> "" Then
            MsgBox gUser + ", This lot is already transfer through " + mFindDoc, vbOKOnly + vbInformation
            Exit Sub
        End If
        
        'If txtQty.text > Val(FindValue("Select IsNull(F014,'') from Addonwo where YearCode+Type+Prefix+Srl='" + txtprodwonumber.text + "'")) Then
        '    MsgBox "Dear " + gUser + ", Entered qty. is greater than alloted qty. Can't Accept", vbOKOnly + vbInformation
        '    Exit Sub
        'End If
    End If
    
    Call lockcontroltagwise(frmgoodstrn, True, "")
    If entrymodep = "Edit" Then
        Dim mdupsno As String
        mdupsno = FindSno(txtsno.text)
        mdupsno = "'" + mdupsno + "','" + txtsno.text + "'"
        rsStock.CursorLocation = adUseClient
        rsStock.Open "delete from " + mTempStock + " where type='" + mtype + "' and srl='" + msrl + "' and sno in (" + mdupsno + ")", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    End If
    
    Dim mFromGodown As String
    mFromGodown = FindValue("select code from stores where name='" + cmbgodown.text + "' and branch='" + gBranch + "'")
    mToGodown = FindValue("select code from stores where name='" + cmbgodownto.text + "' and branch='" + gBranch + "'")
    If gCompany = "PARIKH" Or gCompany = "KNACK" Then
        If Val(FindValue("Select IsNull(sum(Qty),0) from Stock where Batch='" + txtbatch.text + "' and Store='" + mFromGodown + "' and Branch='" + gBranch + "' and NotinStock=0")) < Val(txtqty.text) Then
            MsgBox gUser + ", Batch wise stock goes negative(-)", vbOKOnly + vbInformation
            Exit Sub
        End If
        If Val(FindValue("Select IsNull(sum(Qty2),0) from Stock where Batch='" + txtbatch.text + "' and Store='" + mFromGodown + "' and Branch='" + gBranch + "' and NotinStock=0")) < Val(txtqty2.text) Then
            MsgBox gUser + ", Batch wise stock goes negative(-)", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    'Dim mWoParent As String, mLotCount As New ADODB.Recordset
    'mWoParent = FindValue("Select Isnull(Woparent,'') From Workorder Where Yearcode+Type+Prefix+Srl In (" + txtwonumber.text + ")")
    'msqlstr = "Select * from Workorder Where Yearcode+Type+Prefix+Srl IN (" + mWoParent + ")"
    'mLotCount.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
    
    'Do While mLotCount.EOF <> True
        rsStock.CursorLocation = adUseClient
        rsStock.Open "select * from " + mTempStock + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        For i = 1 To 2
            rsStock.AddNew
            Call NullValueChange(rsStock)
            rsStock!Yearcode = gYearcode
            rsStock!MainType = "IV"
            rsStock!SubType = "GT"
            rsStock!Type = mtype
            rsStock!Prefix = mprefix
            rsStock!srl = msrl
            rsStock!Branch = gBranch
            rsStock!Code = cmbitemcode.text
            rsStock!Shift = Val(cmbshift.text)
            rsStock!QCRequire = FindValue("Select IsNull(QAReqd,0) from ItemMaster where Code='" + cmbitemcode.text + "'")
            
            rsStock!CurrName = "INR"
            rsStock!CurrRate = 1
            If i = 1 Then
                'Dim mSno As String, mSnoCheck As String
                'mSno = FindValue("Select Max(Isnull(Sno,'')) From " + mTempStock + "")
                'If mSno = "" Then
                '    mSno = "00001"
                'End If
                'mSnoCheck = FindData("" + mTempStock + "", "Sno", "Sno='" + mSno + "'")
                'If mSnoCheck <> "" Then
                '    mSno = FindSno(mSno)
                'Else
                '    mSno = mSno
                'End If
                rsStock!sno = txtsno.text
                rsStock!Party = mToGodown
                rsStock!Store = IIf(mFromGodown <> "", mFromGodown, "000001")
                rsStock!Qty = Round(txtqty.text * -1, 4)
                rsStock!Qty2 = txtqty2.text * -1
                'rsStock!Qty = Round(mLotCount!Qty * -1, 4)
                'rsStock!Qty2 = mLotCount!Qty2 * -1
                rsStock!Amt = txtamt.text * -1
                rsStock!agreementnumber = "{"
            Else
                mSno = FindSno(txtsno.text)
                rsStock!Party = mFromGodown
                rsStock!sno = mSno
                rsStock!Store = IIf(mToGodown <> "", mToGodown, "000001")
                rsStock!Qty = Round(txtqty.text, 4)
                rsStock!Qty2 = txtqty2.text
                'rsStock!Qty = Round(mLotCount!Qty, 4)
                'rsStock!Qty2 = mLotCount!Qty2
                rsStock!Amt = txtamt.text
                rsStock!agreementnumber = "}"
            End If
            
            rsStock!Unit = lblunit.Caption
            If cmbunit2.Visible = True And cmbunit2.text <> "" Then rsStock!Unit2 = cmbunit2.text
            rsStock!PerUnit = lblunit.Caption
            rsStock!Rate = txtrate.text
            rsStock!unitRate = Val(txtrate.text)
            rsStock!rateper = txtper.text
            rsStock!Narr = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
            rsStock!notinstock = 0
            rsStock!zQty = Trim(Str(Val(txtqty.text)))
            rsStock!Batch = IIf(txtbatch.text <> "", txtbatch.text, "")
            rsStock!mfgdate = datemfg.mDocDate
            rsStock!ExpDate = dateexpiry.mDocDate
            rsStock!Chlndate = DateDoc.mDocDate
            rsStock!taxable = txtamt.text
            rsStock!Pending = 0
            rsStock!authorise = "A01"
            rsStock!authids = gUser
            rsStock!prodate = DateDoc.mDocDate
            rsStock!hwserial = gHWSerial
            rsStock!hwserial2 = gHWSerial2
            rsStock!cancelled = 0
            rsStock!FirstSNo = IIf(mRowSel = 1, 1, 0)
            rsStock!Wonumber = IIf(txtprodwonumber.text <> "", txtprodwonumber.text, "")
            'rsStock!Wonumber = mLotCount!YearCode + mLotCount!Type + mLotCount!Prefix + mLotCount!srl
            rsStock!QCDone = 1
            rsStock!ProcessStage = Val(lblCycle.Caption)
            'If gCompany <> "SURAJ" Then
            '    rsStock!IndNumber = txtIndent.text
            'End If
            rsStock!IndNumber = txtProdIndent.text
            If OptRL.Value = True Then
                'Remove mark for rl flag
                rsStock!WasteFlag = "R"
                'rsStock!WasteFlag = "W"
            ElseIf InStr(1, rsStock!Code, "Scrap") <> 0 Then
                rsStock!WasteFlag = "W"
            Else
                rsStock!WasteFlag = ""
            End If
            Call allocation.SaveData(rsStock)
            rsStock.Update
        Next
        rsStock.Close
        'mLotCount.MoveNext
    'Loop
    'mLotCount.Close
    'If gCompany = "PARIKH" Then
    '    mSno = txtsno.text
    '    ParikhBarCodePrint
    'End If
    
    'Call prodaddon.TempSaveData("IM", "GT", mtype, mprefix, msrl, txtsno.text, cmbitemcode.text)
    Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
    FrameProduct.Visible = False
End Sub

Private Sub cmddiscard_Click()
    FrameProduct.Visible = False
    Call lockcontroltagwise(frmgoodstrn, True, "")
    cmdprodadd.SetFocus
End Sub

Private Sub cmdexit_Click()
    Call tempfiledelete(mTempAlloc)
    Call tempfiledelete(mTempStock)
    'prodaddon.deletetempfile
    Unload FrmItemAddon
    Unload FrmAddon
    Unload frmgoodstrn
    Unload frmmain
    'Unload Me
End Sub

Private Sub cmdprodadd_Click()
    lblCycle.Tag = ""
    Call lockcontroltagwise(frmgoodstrn, False, "")
    entrymodep = "Add"
    FrameProduct.Top = (frmgoodstrn.Height - FrameProduct.Height) / 2
    FrameProduct.Left = (frmgoodstrn.Width - FrameProduct.Width) / 2
    FrameProduct.Visible = True
    Call txtboxtextblanktagwise(frmgoodstrn, "PROD")
    txtper.text = 1
    'mSno = gridproduct.TextMatrix(gridproduct.Rows - 2, 1)
    mSno = FindValue("select isnull(max(sno),'') as sno from " + mTempStock)
    
    txtsno.text = FindSno(mSno)
    txtqty.GetData 0
    txtqty2.GetData 0
    cmbitemcode.text = ""
    cmbitemname.text = ""
    allocation.BlankGrid
    txtprodwonumber.text = ""
    txtProdIndent.text = ""
    If mDefGodown <> "" Then cmbgodown.text = mDefGodown
    'If cmbgodownto.ListCount > 0 Then cmbgodownto.ListIndex = 0
    If cmbissuedby.ListCount > 0 Then cmbissuedby.ListIndex = 0
    If cmbissuedto.ListCount > 0 Then cmbissuedto.ListIndex = 0
    
    If gCompany = "PARIKH" Then cmdbatch.Enabled = False
    Call txtper.GetData(1)
    
    If Val(txtsno.text) = 1 Then
        cmbitemcode.SetFocus
    End If
    txtProdIndent.Enabled = True
    
    Call FrmItemAddon.BlankGrid
    'If cmbgodown.Enabled = False Then cmdRejected.Visible = False
End Sub

Private Sub cmdsave_Click()
    Dim mproddetail As Currency
    mproddetail = FindValue("select count(*) from " + mTempStock)
    If mproddetail = 0 Then
        MsgBox "Dear " + gUser + ", No product detail entered", vbOKOnly + vbInformation
        Exit Sub
    End If
    If gCompany = "PARIKH" Or gCompany = "KNACK" Or gCompany = "SURAJ" Then
        If Trim(txtbatch.text) = "" Then
            If gCompany = "SURAJ" Then
                MsgBox "Heat No. not entered", vbOKOnly + vbInformation
            Else
                MsgBox "Batch No. not entered", vbOKOnly + vbInformation
            End If
            Exit Sub
        End If
    End If
    If CheckPeriodLock(mtype, DateDoc.mDate) = True Then
        DateDoc.datesetfocus
        Exit Sub
    End If
    
    If mNegStock = "R" Then
        i = 0
        OpenRsView rsStock, mTempStock, " Qty<0"
        Dim mAllocStr As String
        With rsStock
            If .EOF = False Then
                .MoveFirst
                Do While .EOF = False
                    i = i + 1
                    If !Qty < 0 Then
                        mAllocStr = FetchAllocation(rsStock)
                        If GetNegStockItem(mNegStock, !Code) <> "" Then
                            If Abs(!Qty) > GetStock(!Code, "", !Store, mAllocStr) Then
                                MsgBox "Dear " + gUser + ", Stock goes Negative(-) in Code " + !Code + "  Sno." + !sno, vbOKOnly + vbInformation
                                If mNegStock = "R" Then Exit Sub
                            End If
                            If Abs(!Qty2) > GetStockQty2(!Code, "", !Store, mAllocStr) Then
                                MsgBox "Dear " + gUser + ", Stock goes Negative(-) in Code " + !Code + "  Sno." + !sno, vbOKOnly + vbInformation
                                If mNegStock = "R" Then Exit Sub
                            End If
                        End If
                    End If
                    .MoveNext
                Loop
            End If
        End With
        rsStock.Close
    End If
    
    Dim mQtyCheck As String
    mQtyCheck = FindValue("Select Isnull(Type,'') from " + mTempStock + " Where Qty2 = 0")
    
    If mQtyCheck <> "" Then
        MsgBox "Dear " + gUser + ", Second qty not entered Can't save, vbOKOnly + vbInformation"
        Exit Sub
    End If
    'Stock Reservation
    If Dir(App.Path + "\TfatStockReservation.Inf") <> "" Then
        OpenRsView rsStock, mTempStock, " Qty<0"
        If rsStock.RecordCount > 0 Then
            If FindValue("Select IsNull(Batch,'') from StockReserveBatch where Code='" + rsStock!Code + "' and Batch='" + rsStock!Batch + "' and Branch='" + gBranch + "' and YearCode='" + Left(rsStock!Wonumber, 11) + "' and Type='" + Mid(rsStock!Wonumber, 12, 3) + "' and Prefix='" + Mid(rsStock!Wonumber, 15, 8) + "' and Srl='" + Right(rsStock!Wonumber, 6) + "'") = "" Then
                MsgBox "Batch No." + rsStock!Batch + " is not reserve for selected work order no. Can't Accept...", vbOKOnly + vbInformation
                rsStock.Close
                Exit Sub
            End If
        End If
        rsStock.Close
    End If
    
    If gCompany = "PARIKH" Then
        Dim mNo As Integer
        mNo = Val(FindValue("Select count(*) from " + mTempStock + " where Ltrim(Rtrim(Batch))=''"))
        If mNo > 0 Then
            MsgBox "Batch no. not entered in sr." + CStr(mNo) + ". Can't Accept", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    If UCase(Entrymode) = "ADD" Then
        mYearCode = gYearcode
        mtype = gType
        mprefix = getprefix("M", DateDoc.mDocDate)
        txtsrl.text = FindDocno("select isnull(max(srl),'') as srl from stock where yearcode='" + mYearCode + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
        If Len(txtsrl.text) < 6 Then txtsrl.text = PAD(txtsrl.text, 6, "0")
        msrl = txtsrl.text
        
        Dim mStart As String, mEnd As String
        mStart = FindData("DocTypes", "LimitFrom", "Code='" + mtype + "' and Branch='" + gBranch + "'")
        mEnd = FindData("DocTypes", "LimitTo", "Code='" + mtype + "' and Branch='" + gBranch + "'")
        mvauto = IIf(FindData("DocTypes", "VAuto", "Code='" + mtype + "' and Branch='" + gBranch + "'") = "Y", True, False)
        If Val(mStart) > Val(txtsrl.text) Then txtsrl.text = mStart
        If mvauto = False Then
            txtsrl.text = ""
            With frmdocno
                .mtype = mtype
                .mprefix = mprefix
                .mtable = "Stock"
                .mDocDate = DateDoc.mDocDate
                .Show vbModal
                If .Tag <> "" Then
                    txtsrl.text = .Tag
                    If Val(mStart) > Val(txtsrl.text) Then txtsrl.text = mStart
                    msrl = txtsrl.text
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
    If KeyAscii = 13 Then cmdaddon.SetFocus
End Sub

Private Function SaveData()
    Dim mTouchValue As String
    Dim mTouchdate As String
    Dim mTime As String
    
    Me.MousePointer = vbHourglass
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select getdate() as touchdate", CnnDatabase, adOpenStatic, adLockReadOnly
    mTouchdate = Format(rsStock.Fields("touchdate"), "dd/mm/yyyy")
    mTouchValue = Format(rsStock.Fields("touchdate"), "hh:mm:ss")
    mTouchValue = Mid(mTouchdate, 7, 4) + Mid(mTouchdate, 4, 2) + Mid(mTouchdate, 1, 2) + Mid(mTouchValue, 1, 2) + Mid(mTouchValue, 4, 2)
    mTouchdate = Format(rsStock.Fields("touchdate"), "mm/dd/yyyy") + " " + Format(rsStock.Fields("touchdate"), "hh:mm:ss")
    rsStock.Close
    
    Dim mDate As String
    mDate = Format(DateDoc.mDocDate, "mm/dd/yyyy")
    
    msqlstr = "update " + mTempStock + " set YearCode='" + mYearCode + "',srl='" + msrl + "',prefix='" + mprefix + "',docdate='" + mDate + "',orddate='" + mDate + "',touchvalue=" + Trim(Str(mTouchValue)) + ",authids='" + gUser + "',billdate='" + mDate + "',chlnnumber='" + msrl + "',prodate='" + mTouchdate + "',Shift=" + cmbshift.text
    CnnDatabase.Execute msqlstr
    CnnDatabase.Execute "update " + mTempStock + " set firstsno=1 where sno=(select top 1 sno from " + mTempStock + " as a order by sno)"
    
    CnnDatabase.BeginTrans
    
    If Entrymode = "Edit" Then
        CnnDatabase.Execute "delete from stock where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        CnnDatabase.Execute "delete from [addon@d] where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        CnnDatabase.Execute "delete from HPCRLabour where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        CnnDatabase.Execute "delete from addongt where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    End If
    
    'Stock Table Posting
    CnnDatabase.Execute "insert into stock select * from " + mTempStock
    
    'HPCRLabour
    Dim rslabour As New ADODB.Recordset
    rslabour.CursorLocation = adUseClient
    rslabour.Open "select * from HPCRLabour where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from " + mTempStock + " order by sno", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    With rsStock
        rslabour.AddNew
        Call NullValueChange(rslabour)
        rslabour!Branch = .Fields("branch")
        rslabour!Shift = .Fields("shift")
        rslabour!EmpID = .Fields("empid")
        rslabour!authorise = .Fields("authorise")
        rslabour!TouchValue = .Fields("touchvalue")
        rslabour!Docdate = .Fields("docdate")
        rslabour!Desgn = ""
        rslabour!Rate = .Fields("rate")
        rslabour!authids = .Fields("authids")
        rslabour!Mould = ""
        rslabour!Code = .Fields("code")
        rslabour!Yearcode = .Fields("yearcode")
        rslabour!hwserial = .Fields("hwserial")
        rslabour!srl = .Fields("srl")
        rslabour!Type = .Fields("type")
        rslabour!Prefix = .Fields("prefix")
        rslabour!SrlInStock = ""
        rslabour!Qty = .Fields("qty")
        rslabour!sno = .Fields("sno")
        rslabour!Store = .Fields("store")
        rslabour!hwserial2 = .Fields("hwserial2")
        'rslabour!HoursWorked = .Fields("hoursworked")
        rslabour!MCSerial = .Fields("mcserial")
        rslabour!FirstSNo = .Fields("firstsno")
        rslabour!QtyEqsn = .Fields("QtyEqsn")
        rslabour!enteredby = .Fields("EnteredBy")
        
        For i = 0 To rsStock.Fields.Count - 1
            If UCase(Mid(rsStock.Fields(i).Name, 1, 1)) = "X" Then
                rslabour.Fields(rsStock.Fields(i).Name) = rsStock.Fields(i)
                For x = 0 To rslabour.Fields.Count - 1
                    If rslabour.Fields(x).Name = "Y" + Trim(Mid(rsStock.Fields(i).Name, 2, 20)) Then
                       rslabour.Fields("Y" + Trim(Mid(rsStock.Fields(i).Name, 2, 20))) = rsStock.Fields(i)
                    End If
                Next
            End If
        Next
        rslabour.Update
        
        If gCompany = "SURAJ" Then
            rsStock.MoveFirst
            Do While rsStock.EOF = False
                If rsStock!Qty2 > 0 And rsStock!WasteFlag = "W" Then
                    CnnDatabase.Execute "Update Stock set Pending=Pending -" + CStr(rsStock!Qty2) _
                        & " Where YearCode='" + Mid(rsStock!IssueNo, 1, 11) + "'" _
                        & " And Type='" + Mid(rsStock!IssueNo, 12, 3) + "'" _
                        & " And Prefix='" + Mid(rsStock!IssueNo, 15, 8) + "'" _
                        & " And Sno='" + Mid(rsStock!IssueNo, 23, 5) + "'" _
                        & " And Srl='" + Mid(rsStock!IssueNo, 28, 10) + "'" _
                        & " And Branch='" + gBranch + "'"
                End If
                rsStock.MoveNext
            Loop
        End If
    End With
    rsStock.Close
    rslabour.Close
    
    'Addon Update
    'Call addon.SaveData(gYearcode, "IV", "GT", mtype, mprefix, msrl, Trim(Str(mTouchValue)), DateDoc.mDocDate)
    'Call prodaddon.SaveData(gYearcode, "IV", "GT", mtype, mprefix, msrl, Trim(Str(mTouchValue)), DateDoc.mDocDate)
    'FrmItemAddon.SaveData gYearcode, "IM", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    
    FrmItemAddon.SaveData gYearcode, "IV", gSubtype, gType, gPrefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    FrmAddon.SaveData gYearcode, "IV", gSubtype, gType, gPrefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    
    
    
    
    Me.MousePointer = vbDefault
    
    CnnDatabase.CommitTrans
    
    'Update Pending Indent Qty.
    'Changed on 14-03-2011
    'msqlstr = "Update IndentStk set Pending=Qty-" _
    '    & " IsNull((Select Sum(abs(Qty)) From Stock Where IndNumber=IndentStk.YearCode+IndentStk.Type+IndentStk.Prefix+IndentStk.Sno+IndentStk.Srl And Qty>0),0)" _
    '    & " Where YearCode+Type+Prefix+Sno+Srl in (Select IndNumber From " + mTempStock + " Where Qty>0 and Ltrim(Rtrim(IndNumber))<>'')"
    'CnnDatabase.Execute msqlstr
    OpenRsView rsStock, mTempStock, "Qty>0 and Ltrim(Rtrim(IndNumber))<>'' And WasteFlag=''", , "IndNumber"
    If rsStock.EOF = False Then
        rsStock.MoveFirst
        Do While rsStock.EOF = False
            msqlstr = "Update IndentStk set Pending=Qty-" _
                & " IsNull((Select Sum(abs(Qty)) From Stock Where IndNumber=IndentStk.YearCode+IndentStk.Type+IndentStk.Prefix+IndentStk.Sno+IndentStk.Srl And Qty>0 And Wasteflag=''),0)" _
                & " Where YearCode='" + Left(rsStock!IndNumber, 11) + "' And Branch='" + gBranch + "' And Type='" + Mid(rsStock!IndNumber, 12, 3) + "' And Prefix='" + Mid(rsStock!IndNumber, 15, 8) + "' And Sno='" + Mid(rsStock!IndNumber, 23, 5) + "' And Srl='" + Right(rsStock!IndNumber, 6) + "'"
            CnnDatabase.Execute msqlstr
            
            msqlstr = "Update IndentStk set Pending2=Qty2-" _
                & " IsNull((Select Sum(abs(Qty2)) From Stock Where IndNumber=IndentStk.YearCode+IndentStk.Type+IndentStk.Prefix+IndentStk.Sno+IndentStk.Srl And Qty>0 And Wasteflag=''),0)" _
                & " Where YearCode='" + Left(rsStock!IndNumber, 11) + "' And Branch='" + gBranch + "' And Type='" + Mid(rsStock!IndNumber, 12, 3) + "' And Prefix='" + Mid(rsStock!IndNumber, 15, 8) + "' And Sno='" + Mid(rsStock!IndNumber, 23, 5) + "' And Srl='" + Right(rsStock!IndNumber, 6) + "'"
            CnnDatabase.Execute msqlstr
            
            rsStock.MoveNext
        Loop
    End If
    rsStock.Close
    
    PostSaveQuery mYearCode, gBranch, mtype, mprefix, msrl
    
    If gCompany = "PARIKH" Then
        Dim rsInvent As New ADODB.Recordset
        rsInvent.CursorLocation = adUseClient
        rsInvent.Open "Select * from " + mTempStock + " where Qty<0", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsInvent.EOF = False Then
            rsInvent.MoveFirst
            Do While rsInvent.EOF = False
                mSno = rsInvent!sno
                ParikhBarCodePrint
                rsInvent.MoveNext
            Loop
        End If
        rsInvent.Close
    End If
    
    If Entrymode = "Edit" Then
        cmdexit_Click
    Else
        DeleteData mTempStock, ""
        DeleteData mTempAlloc, ""
        addon.deletedatafromtmp
        
        gridproduct.Rows = 1
        gridproduct.Rows = 2
        gridproduct.FixedRows = 1
        'If gCompany = "SURAJ" Then
            gType = mtype: gPrefix = mprefix: gSrl = msrl
            cmdprint_Click
        'End If
        
    End If
    'Call tempfiledelete(mTempAlloc)
    'Call tempfiledelete(mTempStock)
    'Call tempfiledelete(mTempStock)
End Function

Private Function defvartrtype()
    Dim rstrtype As New ADODB.Recordset
    With rstrtype
        OpenRsView rstrtype, "DocTypes", "Code='" + mtype + "' and Branch='" + gBranch + "'"
        If .EOF = False Then
            lblheading.Caption = !Name
            lblentrymode.Caption = Entrymode + " Mode"
            mDefGodown = FindValue("select name from stores where code='" + !DefaultStore + "' and Branch='" + gBranch + "'")
            mDefGodownTo = FindValue("select name from stores where code='" + !DefaultStoreto + "' and Branch='" + gBranch + "'")
            mDefaultStore = !DefaultStore
            mDefaultStoreTo = !DefaultStoreto
            lblheading.Caption = !Name + " - " + !Code
            If mDefGodown <> "" Then
                cmbgodown.text = mDefGodown
                cmbgodown.Enabled = False
                If Right(mtype, 2) = "T7" Then cmbgodown.Enabled = True
            End If
            If mDefGodownTo <> "" Then
                cmbgodownto.text = mDefGodownTo
                cmbgodownto.Enabled = False
                If Right(mtype, 2) = "T7" Then cmbgodownto.Enabled = True
            End If
            mNegStock = IIf(!NegStock = True, "R", "")
            mLockProcess = IIf(!LockProcess = True, True, False)
        End If
        .Close
    End With
End Function

Private Sub gridproduct_dblClick()
    cmdprodchange_Click
End Sub

Private Sub lblTo_Click()
    'cmbgodownto.Enabled = True
    'If lblCycle.Tag <> "S" Then lblCycle.Caption = Val(lblCycle.Caption) + 1
    'lblCycle.Tag = "S"
End Sub

Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
End Sub

Private Sub printdoc_printdoc()
    pointerglass
    Call PrintVoucher(gYearcode, gType, gPrefix, gSrl, printdoc.mdesignname)
    printdoc.Visible = False
    pointerdefault
End Sub

Private Sub txtbatch_Lostfocus()
'    Dim mcheckbatch As String
'    If txtbatch.text <> "" Then
'    mcheckbatch = FindValue("Select Batch From Stock Where Batch = '" + txtbatch.text + "'")
'    If mcheckbatch = "" Then
'        MsgBox "Heat no not found", vbOKOnly + vbInformation
'        txtbatch.SetFocus
'        Exit Sub
'    End If
'    End If
End Sub

Private Sub txtBatchSel_Click()
    If txtWonumber.text = "" Then
        MsgBox "Workorder no. not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If gCompany = "PARIKH" Then
        If cmbToGodown.ListIndex = -1 Then
            MsgBox "StoreTo not selected", vbOKOnly + vbInformation
            Exit Sub
        End If
        mDefaultStoreTo = FindValue("Select code from stores where name='" + cmbToGodown.text + "'")
    End If
    
    If mDefaultStore = "" Or mDefaultStoreTo = "" Then
        MsgBox "Default From & To godown not selected in transaction type", vbOKOnly + vbInformation
        Exit Sub
    End If

    Dim mIndentItem As String, mFinishItem As String
    Dim mAllocStr As String
    Dim mAllocField As String
    Dim agtype As String
    mFinishItem = FindValue("Select IsNull(code,'') from workorder where YearCode+Type+Prefix+Srl='" + txtWonumber.text + "' and SubType in ('MP','GT','IC','RP') and Qty>0")
    OpenRsView rsStock, "WorkOrder", "YearCode+Type+Prefix+Srl='" + txtWonumber.text + "'"
    For i = 0 To rsStock.Fields.Count - 1
        If Left(UCase(rsStock.Fields(i).Name), 1) = "X" Then mAllocField = mAllocField + rsStock.Fields(i).Name + ","
    Next
    rsStock.Close
    
    mFinishItem = ""
    
    If InStr(UCase(lblheading.Caption), "SLITTING") <> 0 And gCompany = "PARIKH" Then
        OpenRsView rsStock, "Stock", "WONumber='" + txtWonumber.text + "' And Qty>0 And Type in ('MSG','MSN') ", , "Distinct Code"
    Else
        OpenRsView rsStock, "Stock", "WONumber='" + txtWonumber.text + "' And Qty>0 and notinstock = 0", , "Distinct Code"
    End If
    If rsStock.RecordCount > 0 Then
        rsStock.MoveFirst
        Do While rsStock.EOF = False
            mFinishItem = mFinishItem + "'" + rsStock!Code + "',"
            rsStock.MoveNext
        Loop
    End If
    rsStock.Close
    
    If mFinishItem <> "" Then mFinishItem = Mid(mFinishItem, 1, Len(mFinishItem) - 1)
    
    If mFinishItem + mIndentItem = "" Then
        MsgBox "Dear User, Workorder no. or Indent no. not select proper", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mQty As Currency, mQty1 As Currency, rsBatchNew As New ADODB.Recordset
    If mAllocField <> "" Then mAllocField = Mid(mAllocField, 1, Len(mAllocField) - 1)
    mIndentItem = FindValue("Select Code from IndentStk where YearCode+TYpe+Prefix+Sno+Srl='" + txtIndent.text + "'")
    With frmpickdata
        .Tag = "Batch"
        '01042008WRK        000123
        If InStr("100011 100046", mDefaultStore) <> 0 Then
            '100011,100046  Slitting store
            '.mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where SubTYpe='MP' And Store='" + mDefaultStore + "' And SubType='MP' And NotinStock=0 And Left(WONumber,19)='" + Left(txtwonumber.text, 19) + "' And Right(WONumber,6)='" + Right(txtwonumber.text, 6) + "'  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " Group By Batch,ExpDate,MfgDate,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
            .mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Store='" + mDefaultStore + "' And NotinStock=0 And Left(WONumber,19)='" + Left(txtWonumber.text, 19) + "' And Right(WONumber,6)='" + Right(txtWonumber.text, 6) + "'  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") _
                & " And Batch in (Select distinct Batch from Stock S where Store='" + mDefaultStore + "' And NotinStock=0 And SubType='MP' and Qty>0 And Left(WONumber,19)='" + Left(txtWonumber.text, 19) + "' And Right(WONumber,6)='" + Right(txtWonumber.text, 6) + "')" _
                & " Group By Batch,ExpDate,MfgDate,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
        Else
            'Changed On 26/08/2011 For Parikh Pick below list on basis of selected workorder
            '.mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Store='" + mDefaultStore + "' And NotinStock=0  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " Group By Batch,ExpDate,MfgDate,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
            .mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Store='" + mDefaultStore + "' And NotinStock=0  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " And WONumber='" + txtWonumber.text + "' Group By Batch,ExpDate,MfgDate,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
            '.mRepStr = "Select Batch,Sum(Qty) as Qty,MFGDate,Expdate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Store='" + mDefaultStore + "' And NotinStock=0  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " And WONumber='" + txtWoNumber.text + "' Group By Batch,Code,Mfgdate,Expdate Having(Sum(Qty))>0 Order by [Product Name],Batch"
        End If
        .mMultiSelect = True
        .Show vbModal
        If .Tag <> "" Then
            ''DeleteData mTempStock, ""
            Dim rsBatch As New ADODB.Recordset
            Dim mSno As String, Y As Integer
            DeleteData mTempStock, ""
            OpenRsAdd rsStock, mTempStock, ""
            OpenRsView rsBatch, "", "", "Select distinct Code,Batch," + mAllocField + " From Stock where Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + txtWonumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'"
            If rsBatch.EOF = False Then
                rsBatch.MoveFirst
                Do While rsBatch.EOF = False
                    For i = 1 To 2
                        rsBatchNew.CursorLocation = adUseClient
                        rsBatchNew.Open "Select IsNull(sum(Qty),0) as Qty,IsNull(sum(Qty2),0) as Qty2 from Stock where Batch='" + rsBatch!Batch + "' And Code='" + rsBatch!Code + "' and  Store='" + mDefaultStore + "' And NotinStock=0", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
                        If rsBatchNew.EOF = False Then
                            mQty = rsBatchNew!Qty
                            mQty1 = rsBatchNew!Qty2
                        Else
                            mQty = 0
                            mQty1 = 0
                        End If
                        rsBatchNew.Close
                        
                        mSno = FindValue("Select IsNull(Max(sno),'') from " + mTempStock)
                        mSno = FindSno(mSno)
                        rsStock.AddNew
                        Call NullValueChange(rsStock)
                        rsStock!Yearcode = gYearcode
                        rsStock!MainType = "IV"
                        rsStock!SubType = "GT"
                        rsStock!Type = mtype
                        rsStock!Prefix = mprefix
                        rsStock!srl = msrl
                        rsStock!sno = mSno
                        rsStock!Branch = gBranch
                        rsStock!Code = rsBatch!Code
                        rsStock!Shift = Val(cmbshift.text)
                        'rsStock!QcDone = 1
                        Dim wt As String
                        'rsStock!wt = rsBatch!wt
                        wt = FindValue("Select Top 1 Isnull(Wt,0) From Stock where Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + txtWonumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        rsStock!wt = Val(wt)
                        'rsItemCode.MoveFirst
                        'rsItemCode.Find ("code='" + mItemCode + "'")
                        'If rsItemCode.EOF = False Then
                        '    rsStock!QcRequire = rsItemCode.Fields("QAReqd")
                        'End If
                        rsStock!QCRequire = FindValue("Select IsNull(QAReqd,0) from ItemMaster where Code='" + rsBatch!Code + "'")
                        
                        rsStock!CurrName = "INR"
                        rsStock!CurrRate = 1
                        If i = 1 Then
                            rsStock!Party = mDefaultStoreTo
                            rsStock!Store = mDefaultStore
                            rsStock!Qty = mQty * -1
                            rsStock!Qty2 = mQty1 * -1
                            rsStock!agreementnumber = "{"
                        Else
                            rsStock!Party = mDefaultStore
                            rsStock!Store = mDefaultStoreTo
                            rsStock!Qty = mQty
                            rsStock!Qty2 = mQty1
                            rsStock!agreementnumber = "}"
                        End If
                        
                        
                        rsStock!Unit = FindValue("Select Top 1 Isnull(Unit,'') From Stock where Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + txtWonumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        'rsStock!PerUnit = rsBatch!Unit
                        rsStock!PerUnit = FindValue("Select Top 1 Isnull(Unit,'') From Stock where Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + txtWonumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        'rsStock!Unit2 = rsBatch!Unit2
                        rsStock!Unit2 = FindValue("Select Top 1 Isnull(Unit2,'') From Stock where Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + txtWonumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        Dim Rate As String
                        Rate = FindValue("Select Top 1 Isnull(Rate,0) From Stock where Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + txtWonumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        rsStock!Rate = Val(Rate)
                        rsStock!Amt = Round(mQty * rsStock!Rate, 2)
                        rsStock!unitRate = rsStock!Rate
                        rsStock!rateper = txtper.text
                        
                        rsStock!zQty = Trim(Str(mQty))
                        rsStock!Batch = rsBatch!Batch
                        Dim mfgdate As String, ExpDate As String
                        mfgdate = FindValue("Select Top 1 MfgDate From Stock where Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + txtWonumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        ExpDate = FindValue("Select Top 1 ExpDate From Stock where Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + txtWonumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        rsStock!mfgdate = mfgdate
                        rsStock!ExpDate = ExpDate
                        rsStock!Chlndate = DateDoc.mDocDate
                        ''.Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
                        rsStock!taxable = rsStock!Amt
                        rsStock!Pending = 0
                        
'------------'Added By Ritesh on 11-Jul-2011
                         
                        agtype = FindValue("Select AuthReq from Doctypes where code = '" + mtype + "' ")
                                               
                        If agtype = True Then
                           rsStock!authorise = "N00"
                           rsStock!QCDone = 0
                           rsStock!notinstock = 1
                        Else
                           rsStock!authorise = "A01"
                           rsStock!QCDone = 1
                           rsStock!notinstock = 0
                        End If
                        
                        rsStock!authids = gUser
                        rsStock!prodate = DateDoc.mDocDate
                        rsStock!hwserial = gHWSerial
                        rsStock!hwserial2 = gHWSerial2
                        rsStock!cancelled = 0
                        rsStock!Wonumber = txtWonumber.text
                        
                        rsStock!IndNumber = txtIndent.text
                        For x = 0 To rsStock.Fields.Count - 1
                            If Left(UCase(rsStock.Fields(x).Name), 1) = "X" Then
                                For Y = 0 To rsBatch.Fields.Count - 1
                                    If UCase(rsStock.Fields(x).Name) = UCase(rsBatch.Fields(Y).Name) Then
                                        rsStock.Fields(x) = rsBatch.Fields(Y)
                                    End If
                                Next
                            End If
                        Next
                        rsStock.Update
                    Next
                    rsBatch.MoveNext
                Loop
            End If
            rsBatch.Close
            rsStock.Close
        End If
    End With
    txtBatchSel.text = ""
    Unload frmpickdata
    Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
    'Added on 07-Jan-2012 by Ritesh
    gridproduct.TopRow = gridproduct.Rows - 1
End Sub

Private Sub txtIndent_DblClick()
    If gCompany = "SURAJ" Then Exit Sub
    With frmpickdata
            .mMultiSelect = False
            If txtWonumber.text <> "" Then
                .mRepStr = " from IndentStk" _
                    & " Inner Join ItemMaster on ItemMaster.Code=IndentStk.Code " _
                    & " Inner Join Stores on IndentStk.Store = Stores.Code And Stores.Branch = IndentStk.Branch " _
                    & " Inner Join Stores Stores1 on IndentStk.Indto = stores1.Code And Stores1.Branch = IndentStk.Branch " _
                    & " Where IndentStk.Pending>0 And IndentStk.Wonumber in (" + txtWonumber.text + ") And IndentStk.Indto = '" + mDefaultStore + "'"
            Else
                .mRepStr = " from IndentStk" _
                    & " Inner Join ItemMaster on ItemMaster.Code=IndentStk.Code " _
                    & " Inner Join Stores on IndentStk.Store = Stores.Code And Stores.Branch = IndentStk.Branch " _
                    & " Inner Join Stores Stores1 on IndentStk.Indto = stores1.Code And Stores1.Branch = IndentStk.Branch " _
                    & " Where IndentStk.Pending>0 And IndentStk.CancFlag = 0 And Indentstk.Subtype ='MR' "
            End If
            .mRepCode = "IndentRep"
            .lblheading.Caption = "Pick From Material Requisition"
            .Tag = "Indent"
            .Show vbModal
            txtIndent.text = .Tag
            mInd = .Tag
            If txtIndent.text <> "" Then
                PickIndent
                txtProdIndent.Locked = True
            End If
    End With
    Unload frmpickdata
End Sub
Private Sub txtProdIndent_DblClick()
   ' If gCompany = "SURAJ" Then Exit Sub
    If UCase(gType) <> "GM1" And UCase(gType) <> "GM2" Then Exit Sub
    txtProdIndent.text = ""
    With frmpickdata
            .mMultiSelect = False
            If gCompany <> "SURAJ" Then
                If txtWonumber.text <> "" Then
                    .mRepStr = " from IndentStk" _
                        & " Inner Join ItemMaster on ItemMaster.Code=IndentStk.Code " _
                        & " Inner Join Stores on IndentStk.Store = Stores.Code And Stores.Branch = IndentStk.Branch " _
                        & " Inner Join Stores Stores1 on IndentStk.Indto = stores1.Code And Stores1.Branch = IndentStk.Branch " _
                        & " Where IndentStk.Pending>0 And IndentStk.Wonumber in (" + txtWonumber.text + ") And IndentStk.Indto = '" + mDefaultStore + "'"
                Else
                    .mRepStr = " from IndentStk" _
                        & " Inner Join ItemMaster on ItemMaster.Code=IndentStk.Code " _
                        & " Inner Join Stores on IndentStk.Store = Stores.Code And Stores.Branch = IndentStk.Branch " _
                        & " Inner Join Stores Stores1 on IndentStk.Indto = stores1.Code And Stores1.Branch = IndentStk.Branch " _
                        & " Where IndentStk.Pending>0 And IndentStk.CancFlag = 0 And Indentstk.Subtype ='MR' "
                End If
            Else
                    .mRepStr = " from IndentStk" _
                        & " Inner Join ItemMaster on ItemMaster.Code=IndentStk.Code " _
                        & " Inner Join Stores on IndentStk.Store = Stores.Code And Stores.Branch = IndentStk.Branch " _
                        & " Inner Join Stores Stores1 on IndentStk.Indto = stores1.Code And Stores1.Branch = IndentStk.Branch " _
                        & " Where IndentStk.Pending>0 And IndentStk.CancFlag = 0 And Indentstk.Subtype ='MR' "
            End If
            .mRepCode = "IndentRep"
            .lblheading.Caption = "Pick From Material Requisition"
            .Tag = "Indent"
            .Show vbModal
            txtProdIndent.text = .Tag
            mInd = .Tag
    End With
    Unload frmpickdata
End Sub
Private Sub txtprodnarr_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           KeyAscii = 0
           cmdAccept.SetFocus
        End If
End Sub
Private Sub txtprodwonumber_DblClick()
    If gCompany <> "SURAJ" Then Exit Sub
    lblCycle.Caption = ""
    With frmpickdata
        .mMultiSelect = False
        Dim mRit As New ADODB.Recordset
        If InStr(1, mDefaultStore, "100085") <> 0 Then
                .mRepStr = "Select A.YearCode,A.Type,A.Prefix,A.Srl,A.Docdate,Itemmaster.Name,A.Code,A.xGrade as Grade,A.xOd as OD,A.xThk as THK,A.xNoi as NOI,A.XLength as Length,A.xSpec as Spec, A.xWfi  as WFI from workorder as a"
                .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code Where a.Branch = '" + gBranch + "' and Right(A.Type,1)='L'  and a.docdate>='01-Apr-2022'"
                If gCompany = "SURAJ" Then
                    If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WSL%' or a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                        .mRepStr = .mRepStr + "  And  a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WML%'"
                    ElseIf InStr(UCase(lblheading.Caption), "WRK") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WPL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WSL%'"
                    End If
                End If
                .mRepStr = .mRepStr + " And a.Pending = 0"
        '100027',
        ElseIf InStr(1, gType, "GP2") <> 0 Then
            .mRepStr = " from workorder as a "
            .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code "
            .mRepStr = frmpickdata.mRepStr + " Inner Join Workorder W On W.Branch='" + gBranch + "' And W.YearCode+W.Type+W.Sno+W.Srl = a.WoParent "
            .mRepStr = frmpickdata.mRepStr + " left Join Ordersstk O On o.Branch='" + gBranch + "' And o.YearCode+o.Type+o.Prefix+o.Sno+o.Srl = w.WoParent "
            .mRepStr = frmpickdata.mRepStr + " Where a.Branch = '" + gBranch + "' And  a.Docdate >='01-Apr-2022'  and Right(A.Type,1)='L' And w.YearCode+W.Type+W.Sno+W.Srl not in (Select W.YearCode+W.Type+W.Sno+W.Srl From Workorder W Inner Join Ordersstk O On o.Branch='" + gBranch + "' And o.YearCode+o.Type+o.Prefix+o.Sno+o.Srl = w.WoParent Where W.Branch='" + gBranch + "' and W.Docdate >='01-Apr-2019'  and Right(W.Type,1)<>'L' and o.Type in ('SET','SDT','HEM','HEF','HEU')) "
            
            If gCompany = "SURAJ" Then
                    If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                        .mRepStr = .mRepStr + "  And  a.Type like '%WSL%' or a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WML%'"
                    ElseIf InStr(UCase(lblheading.Caption), "PTD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WPL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                        .mRepStr = .mRepStr + "  And  a.Type like '%WSL%'"
                    End If
            End If
        ElseIf InStr(1, gType, "GPR") <> 0 Then
            .mRepStr = " from workorder as a "
            .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code "
            .mRepStr = frmpickdata.mRepStr + " Inner Join Workorder W On W.Branch='" + gBranch + "' And W.YearCode+W.Type+W.Sno+W.Srl = a.WoParent "
            .mRepStr = frmpickdata.mRepStr + " Inner Join Ordersstk O On o.Branch='" + gBranch + "' And o.YearCode+o.Type+o.Prefix+o.Sno+o.Srl = w.WoParent "
            .mRepStr = frmpickdata.mRepStr + " Where a.Branch = '" + gBranch + "' And  a.Docdate >='01-Apr-2022'  and Right(A.Type,1)='L' And o.Type in ('SET','SDT','HEM','HEF','HEU') "
            If gCompany = "SURAJ" Then
                    If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                        .mRepStr = .mRepStr + "  And  a.Type like '%WSL%' or a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WML%'"
                    ElseIf InStr(UCase(lblheading.Caption), "PTD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WPL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                        .mRepStr = .mRepStr + "  And  a.Type like '%WSL%'"
                    End If
            End If
        ElseIf InStr(1, mDefaultStore, "100069") <> 0 Then
                .mRepStr = "Select A.YearCode,A.Type,A.Prefix,A.Srl,A.Docdate,Itemmaster.Name,A.Code,A.xGrade as Grade,A.xOd as OD,A.xThk as THK,A.xNoi as NOI,A.XLength as Length,A.xSpec as Spec, A.xWfi  as WFI from workorder as a"
                .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code Where  a.Branch = '" + gBranch + "' and Right(A.Type,1)='L'  and a.docdate>='01-Apr-2022'"
                If gCompany = "SURAJ" Then
                    If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WSL%' or a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                        .mRepStr = .mRepStr + " And  a.Type like '%WML%'"
                    ElseIf InStr(UCase(lblheading.Caption), "WRK") <> 0 Then
                        .mRepStr = .mRepStr + " And  a.Type like '%WPL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WSL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "I.P.D") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WIL%'"
                    End If
                End If
                .mRepStr = .mRepStr + " And a.Pending<>a.Qty"
        ElseIf InStr(1, mDefaultStore, "100027") <> 0 Then
                .mRepStr = "Select A.YearCode,A.Type,A.Prefix,A.Srl,A.Docdate,Itemmaster.Name,A.Code,A.xGrade as Grade,A.xOd as OD,A.xThk as THK,A.xNoi as NOI,A.XLength as Length,A.xSpec as Spec, A.xWfi  as WFI from workorder as a"
                .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code Where  a.Branch = '" + gBranch + "'  and Right(A.Type,1)='L'  and a.docdate>='01-Apr-2022'"
                If gCompany = "SURAJ" Then
                    If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                        .mRepStr = .mRepStr + "  And  a.Type like '%WSL%' or a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WML%'"
                    ElseIf InStr(UCase(lblheading.Caption), "WRK") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WPL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WSL%'"
                    End If
                End If
                .mRepStr = .mRepStr + " And a.Pending<>a.Qty"
                '100047','100127'
        ElseIf InStr(1, mDefaultStore, "100047") <> 0 Then
                .mRepStr = "Select A.YearCode,A.Type,A.Prefix,A.Srl,A.Docdate,Itemmaster.Name,A.Code,A.xGrade as Grade,A.xOd as OD,A.xThk as THK,A.xNoi as NOI,A.XLength as Length,A.xSpec as Spec, A.xWfi  as WFI from workorder as a"
                .mRepStr = frmpickdata.mRepStr + " left outer join itemmaster on itemmaster.code=a.code Where  a.Branch = '" + gBranch + "'  and Right(A.Type,1)='L'  and a.docdate>='01-Apr-2022'"
                If gCompany = "SURAJ" Then
                    If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WSL%' or a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WML%'"
                    ElseIf InStr(UCase(lblheading.Caption), "WRK") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WPL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WSL%'"
                    End If
                End If
                .mRepStr = .mRepStr + " And a.Pending <> a.Qty"
        ElseIf InStr(1, mDefaultStore, "100136") <> 0 Then
                .mRepStr = "Select A.YearCode,A.Type,A.Prefix,A.Srl,A.Docdate,Itemmaster.Name,A.Code,A.xGrade as Grade,A.xOd as OD,A.xThk as THK,A.xNoi as NOI,A.XLength as Length,A.xSpec as Spec, A.xWfi  as WFI from workorder as a"
                .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code Where  a.Branch = '" + gBranch + "'  and Right(A.Type,1)='L' and a.docdate>='01-Apr-2022' "
                If gCompany = "SURAJ" Then
                    If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WSL%' or a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WML%'"
                    ElseIf InStr(UCase(lblheading.Caption), "WRK") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WPL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WSL%'"
                    End If
                End If
                .mRepStr = .mRepStr + " And a.Pending = A.Qty "
        ElseIf InStr(1, UCase(lblheading.Caption), "RAW") = 0 And InStr(1, gType, "GPR") = 0 And InStr(1, gType, "CGT") = 0 And InStr(1, gType, "BGT") = 0 And InStr(1, gType, "MGT") = 0 And InStr(1, gType, "SGT") = 0 Then
                .mRepStr = "Select A.YearCode,A.Type,A.Prefix,A.Srl,A.Docdate,Itemmaster.Name,A.Code,A.xGrade as Grade,A.xOd as OD,A.xThk as THK,A.xNoi as NOI,A.XLength as Length,A.xSpec as Spec, A.xWfi  as WFI from workorder as a"
                .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code "
                .mRepStr = frmpickdata.mRepStr + " Inner Join Workorder W On W.Branch='" + gBranch + "' And W.YearCode+W.Type+W.Sno+W.Srl = a.WoParent "
                .mRepStr = frmpickdata.mRepStr + " left Join Ordersstk O On o.Branch='" + gBranch + "' And o.YearCode+o.Type+o.Prefix+o.Sno+o.Srl = w.WoParent "
                .mRepStr = frmpickdata.mRepStr + " inner join stock s on S.Wonumber = a.YearCode+a.Type+a.Prefix+a.Srl And s.Store ='" + mDefaultStore + "' And s.QcDOne =1 And s.Qty>0 and s.NotinStock=0"
                .mRepStr = frmpickdata.mRepStr + " left outer join stock s1 on s1.Wonumber = a.YearCode+a.Type+a.Prefix+a.Srl And s1.Store ='" + mDefaultStore + "' And s1.QcDOne =1 And s1.Qty<0  And s1.notinstock=0 Where  a.Branch = '" + gBranch + "' and a.Docdate>='01-Apr-2024'  and Right(A.Type,1)='L'  "
                
                If gCompany = "SURAJ" Then
                    If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WSL%' or a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WML%'"
                    ElseIf InStr(UCase(lblheading.Caption), "WRK") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WPL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WSL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "I.P.D") <> 0 Then
                        .mRepStr = .mRepStr + " And a.Type like '%WIL%'"
                    End If
                End If
                .mRepStr = frmpickdata.mRepStr + " Group By S.Qty,A.YearCode,A.Type,A.Prefix,A.Srl,A.Docdate,Itemmaster.Name,A.Code,A.xGrade,A.xOd,A.xThk,A.xNoi,A.XLength,A.xSpec,A.xWfi Having (S.Qty)-isnull(abs(sum(s1.Qty)),0)<>0"
            'End If
        ElseIf InStr(1, gType, "CGT") <> 0 Then
            .mRepStr = " from workorder as a"
            .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code "
            .mRepStr = frmpickdata.mRepStr + " Where  a.Branch = '" + gBranch + "' And A.Pending = 0 and A.Docdate>='01-Apr-2022'  and Right(A.Type,1)='L' "
            If InStr(UCase(lblheading.Caption), "S.T.D") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WSL%' or a.Type like '%WDL%'"
            ElseIf InStr(UCase(lblheading.Caption), "S.P.D") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WDL%'"
            ElseIf InStr(UCase(lblheading.Caption), "M.P.D") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WML%'"
            ElseIf InStr(UCase(lblheading.Caption), "P.T.D") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WPL%'"
            ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WSL%'"
            End If
            
        ElseIf InStr(1, gType, "SGT") <> 0 Then
            .mRepStr = " from workorder as a"
            .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code "
            .mRepStr = frmpickdata.mRepStr + " Where a.Branch = '" + gBranch + "' And A.Pending = 0 and A.Docdate>='01-Apr-2022'  and Right(A.Type,1)='L' "
            If InStr(UCase(lblheading.Caption), "S.T.D") <> 0 Then
                .mRepStr = .mRepStr + " And  a.Type like '%WSL%' or a.Type like '%WDL%'"
            ElseIf InStr(UCase(lblheading.Caption), "S.P.D") <> 0 Then
                .mRepStr = .mRepStr + " And  a.Type like '%WDL%'"
            ElseIf InStr(UCase(lblheading.Caption), "M.P.D") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WML%'"
            ElseIf InStr(UCase(lblheading.Caption), "P.T.D") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WPL%'"
            ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WSL%'"
            End If
            
        ElseIf InStr(1, gType, "BGT") <> 0 Then
            .mRepStr = " from workorder as a"
            .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code "
            .mRepStr = frmpickdata.mRepStr + " Where  a.Branch = '" + gBranch + "' And A.Pending = 0 and A.Docdate>='01-Apr-2022'  and Right(A.Type,1)='L' "
            If InStr(UCase(lblheading.Caption), "S.T.D") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WSL%' or a.Type like '%WDL%'"
            ElseIf InStr(UCase(lblheading.Caption), "S.P.D") <> 0 Then
                .mRepStr = .mRepStr + " And  a.Type like '%WDL%'"
            ElseIf InStr(UCase(lblheading.Caption), "M.P.D") <> 0 Then
                .mRepStr = .mRepStr + " And  a.Type like '%WML%'"
            ElseIf InStr(UCase(lblheading.Caption), "P.T.D") <> 0 Then
                .mRepStr = .mRepStr + " And  a.Type like '%WPL%'"
            ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                .mRepStr = .mRepStr + " And  a.Type like '%WSL%'"
            End If
            
        ElseIf InStr(1, gType, "MGT") <> 0 Then
            .mRepStr = " from workorder as a"
            .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code "
            .mRepStr = frmpickdata.mRepStr + " Where a.Branch = '" + gBranch + "' And  A.Pending = 0 and A.Docdate>='01-Apr-2022' and Right(A.Type,1)='L'  "
            If InStr(UCase(lblheading.Caption), "S.T.D") <> 0 Then
                .mRepStr = .mRepStr + " And  a.Type like '%WSL%'  or a.Type like '%WDL%'"
            ElseIf InStr(UCase(lblheading.Caption), "S.P.D") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WDL%'"
            ElseIf InStr(UCase(lblheading.Caption), "M.P.D") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WML%'"
            ElseIf InStr(UCase(lblheading.Caption), "P.T.D") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WPL%'"
            ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                .mRepStr = .mRepStr + " And a.Type like '%WSL%'"
            End If
        ElseIf gType = "GIA" Then
            .mRepStr = " from workorder as a"
                .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code "
                .mRepStr = frmpickdata.mRepStr + " Inner Join Workorder W On W.Branch='" + gBranch + "' And W.YearCode+W.Type+W.Sno+W.Srl = a.WoParent "
                .mRepStr = frmpickdata.mRepStr + " Left Join Ordersstk O On o.Branch='" + gBranch + "' And o.YearCode+o.Type+o.Prefix+o.Sno+o.Srl = w.WoParent and   o.Type not in ('SET','SDT','HEM','HEF','HEU')"
                .mRepStr = frmpickdata.mRepStr + " Where a.Branch = '" + gBranch + "' And  w.Docdate >='01-Apr-2024'  and A.Type='WIL'  "
           
        Else
            .mRepStr = " from workorder as a"
            .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code "
            .mRepStr = frmpickdata.mRepStr + " Inner Join Workorder W On W.Branch='" + gBranch + "' And W.YearCode+W.Type+W.Sno+W.Srl = a.WoParent "
            .mRepStr = frmpickdata.mRepStr + " Left Join Ordersstk O On o.Branch='" + gBranch + "' And o.YearCode+o.Type+o.Prefix+o.Sno+o.Srl = w.WoParent and   o.Type not in ('SET','SDT','HEM','HEF','HEU')"
            .mRepStr = frmpickdata.mRepStr + " Where a.Branch = '" + gBranch + "' And  w.Docdate >='01-Apr-2024'  and Right(A.Type,1)='L'  "
            
            If gCompany = "SURAJ" Then
                    If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                        .mRepStr = .mRepStr + "  And  a.Type like '%WSL%' or a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WML%'"
                    ElseIf InStr(UCase(lblheading.Caption), "PTD") <> 0 Then
                        .mRepStr = .mRepStr + "  And a.Type like '%WPL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "FFD") <> 0 Then
                        .mRepStr = .mRepStr + "  And  a.Type like '%WSL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "IPD") <> 0 Then
                        .mRepStr = .mRepStr + "  And  a.Type like '%WIL%'"
                    End If
            End If
            
        End If
        
        If InStr(1, mDefaultStore, "100085") = 0 And InStr(1, UCase(lblheading.Caption), "RAW") <> 0 And InStr(1, gType, "CGT") <> 0 And InStr(1, gType, "BGT") <> 0 And InStr(1, gType, "MGT") <> 0 And InStr(1, gType, "SGT") <> 0 Then
            .mRepStr = frmpickdata.mRepStr + "  order by a.docdate,a.type,a.srl"
        End If
        
        .mRepCode = "PICKDATA - WORKORDER"
        .mFormOpen = frmgoodstrn.Name
        .lblheading.Caption = "Pick from Planning Copy"
        .Tag = "WorkOrder"
        .Show vbModal
        If .Tag <> "" Then
            txtprodwonumber.text = .Tag
            mGodown = FindValue("Select IsNull(Code,'') from Stores where name='" + cmbgodown.text + "'")
            If gType = "GIA" Then
            
                    If FindValue("Select Isnull(Sum(Qty),0) from Stock Where Branch = '" + gBranch + "' And Code not like 'Scrap%' and Wasteflag  <>'L' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')") = 0 Or FindValue("Select Isnull(Sum(Qty),0) from Stock Where Branch = '" + gBranch + "' And Code not like 'Scrap%' and Wasteflag  <>'L' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')") = "" Then
                        PickWorkOrder
                    Else
                        MsgBox "Plannig Copy already saved", vbOKOnly + vbInformation
                        Exit Sub
                    End If
            Else
                If InStr(1, UCase(lblheading.Caption), "RAW") = 0 Then
                    'Remove this for Finish Transfer
                    If FindValue("Select Isnull(Sum(Qty),0) from Stock Where  Branch = '" + gBranch + "' And  Code not like 'Scrap%' and Wasteflag  <>'L' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')") <> 0 Then
                        'Remove this for Scrap Transfer
                        'If FindValue("Select Isnull(Sum(Qty),0) from Stock Where Code like 'Scrap%' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')") <> 0 Then
                        'Remove this for RL transfer
                        'If FindValue("Select Isnull(Sum(Qty),0) from Stock Where Code not like 'Scrap%' and Wasteflag  = 'R' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')") <> 0 Then
                        'Remove this for Rejection transfer
                        'If FindValue("Select Isnull(Sum(Qty),0) from Stock Where Code not like 'Scrap%' and Wasteflag  = 'W' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')") <> 0 Then
                        PickWorkOrder
                    Else
                        MsgBox "Plannig Copy already saved", vbOKOnly + vbInformation
                        Exit Sub
                    End If
                Else
                    'RM issue
                    If FindValue("Select Isnull(Sum(Qty),0) from Stock Where Branch = '" + gBranch + "' And Code not like 'Scrap%' and Wasteflag  <>'L' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')") <> 0 Then
                        PickWorkOrder
                    Else
                        MsgBox "Plannig Copy already saved", vbOKOnly + vbInformation
                        Exit Sub
                    End If
                End If
            End If
                    
            Dim mWParent As String
            mWParent = FindValue("Select Isnull(WoParent,'') From WorkOrder Where Branch = '" + gBranch + "' And YearCode+Type+Prefix+Srl = '" + txtprodwonumber.text + "'")
            If FindValue("Select Isnull(Code,'') from docTypes Where Branch = '" + gBranch + "' And Code in (Select substring(Isnull(WoParent,''),12,3) From WorkOrder Where YearCode+Type+Sno+srl = '" + mWParent + "') And Subtype in ('MR','IP')") <> "" Then
                If InStr(UCase(gType), "BGT") <> 0 Or InStr(UCase(gType), "CGT") <> 0 Or InStr(UCase(gType), "GWI") <> 0 Or InStr(UCase(gType), "IGD") <> 0 Or InStr(UCase(gType), "IGT") <> 0 Or InStr(UCase(gType), "MGI") <> 0 Or InStr(UCase(gType), "MGT") <> 0 Or InStr(UCase(gType), "SGT") <> 0 Or InStr(UCase(gType), "TGT") <> 0 Or InStr(UCase(gType), "WGT") <> 0 Then
                    txtProdIndent.text = FindValue("Select Isnull(WoParent,'') From WorkOrder Where Branch = '" + gBranch + "' And YearCode+Type+Sno+srl = '" + mWParent + "'")
                Else
                    txtProdIndent.text = ""
                End If
            Else
                txtProdIndent.text = ""
            End If
        End If
    End With
    Unload frmpickdata
    If mLockProcess = True And Val(lblCycle.Caption) <> 0 Then
        lblCycle.Caption = Val(lblCycle.Caption) + 1
    End If
End Sub

Private Sub txtprodwonumber_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtqty_LostFocus()
    'Call allocation.UnitConvertion(cmbitemcode.text, mtype, mprefix, msrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, True)
    Call txtamt.GetData(txtrate.text * (txtqty.text / IIf(Val(txtper.text) <> 0, Val(txtper.text), 1)))
End Sub

Private Sub txtQty_nextsetfocus()
    txtrate.SetFocus
End Sub

Public Function PickWorkOrder()
    allocation.GridEnable True
    mWONo = txtprodwonumber.text
    mGodown = FindValue("Select IsNull(Code,'') from Stores where Branch = '" + gBranch + "' and  name='" + cmbgodown.text + "'")
    Dim mFindDoc As String
    Dim mRitstr As String
    'mfinddoc = FindValue("select yearcode+'  '+type+srl from stock where subtype='GT' and wonumber='" + txtprodwonumber.text + "' and type='" + mType + "'")
    If mFindDoc <> "" Then
        MsgBox "Dear " + gUser + ", Material already transfer against this work order in doc.no." + mFindDoc, vbOKOnly + vbInfoBackground
        txtprodwonumber.text = ""
        Exit Function
    End If
    
    Dim mPassCycle As String, rsworkorder As New ADODB.Recordset
    mPassCycle = FindValue("select IsNull(F023,'') from AddonWo where Branch = '" + gBranch + "' and yearcode+type+prefix+srl ='" + txtprodwonumber.text + "'")
    'txtbatch.text = FindValue("select IsNull(F020,'') from AddonWo where yearcode+type+prefix+srl='" + txtprodwonumber.text + "'")
    txtbatch.text = FindValue("select IsNull(F020,'') from AddonWo where Branch = '" + gBranch + "' and yearcode+type+prefix+srl in ('" + txtprodwonumber.text + "')")
    
  
  
    'If mGodown = "100005" Or mGodown = "100008" Or mGodown = "100004" Or mGodown = "100012" Or mGodown = "100127" Then
     If InStr(1, gType, "CGT") = 0 And InStr(1, gType, "BGT") = 0 And InStr(1, gType, "MGT") = 0 Then
        If mGodown = "100005" Or mGodown = "100008" Or mGodown = "100004" Or mGodown = "100012" Or mGodown = "100127" Or mGodown = "100158" Or mGodown = "100002" Then
            rsworkorder.Open "Select * from WorkorderStk where Branch = '" + gBranch + "' and yearcode+type+prefix+srl in ('" + txtprodwonumber.text + "')", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rsworkorder.Open "Select * from workorder where Branch = '" + gBranch + "' and yearcode+type+prefix+srl IN ('" + txtprodwonumber.text + "')", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    Else
        If Len(txtprodwonumber.text) > 38 Then
            'Remove this tik mark for applicable only finish transfer
            rsworkorder.Open "Select * from Stock where Branch = '" + gBranch + "' and Qty>0 and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "') And WasteFlag='R' and Code not like 'Scrap%' order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            'Remove this tik mark for applicable only finish transfer
            rsworkorder.Open "Select * from Stock where Branch = '" + gBranch + "' and SubType='MP' and Qty>0 and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')  And WasteFlag='' And Code not like 'Scrap%' order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            'Remove this tik mark for applicable only rl transfer
            'rsworkorder.Open "Select * from Stock Where Qty>0 and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')  And WasteFlag='R' And Code not like 'Scrap%' order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            'Remove this tikmark for Only rejction transfer
           ' rsworkorder.Open "Select * from Stock Where Qty>0 And SubType='MP' and Wonumber in ('" + txtprodwonumber.text + "')  And WasteFlag='W' And Code not like 'Scrap%' order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            'Remove this tik mark for applicable only Scarp transfer
            'rsworkorder.Open "Select * from Stock Where Qty>0 and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')  And Code like 'Scrap%' order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    End If
    If rsworkorder.RecordCount < 1 Then
        rsworkorder.Close
        'remove this tik mark for only rl transfer
        'rsworkorder.Open "Select * from Stock Where SubType='GT' And Code not like 'Scrap%' and Qty>0 and Store='" + mGodown + "' and Wonumber IN ('" + txtprodwonumber.text + "') And WasteFlag='R' order by ProcessStage desc,touchvalue desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        'remove this tik mark for only rej transfer
        'rsworkorder.Open "Select * from Stock Where SubType='GT' And Code not like 'Scrap%' and Qty>0 and Wonumber IN ('" + txtprodwonumber.text + "') And WasteFlag='W' order by ProcessStage desc,touchvalue desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        'remove this tik mark for only finish transfer
        rsworkorder.Open "Select * from Stock Where Branch = '" + gBranch + "' and SubType='GT' And Code not like 'Scrap%' and Qty>0 and Store='" + mGodown + "' and Wonumber IN ('" + txtprodwonumber.text + "') And WasteFlag='' order by ProcessStage desc,touchvalue desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        'remove this tik mark for scrap transfer only
        'rsworkorder.Open "Select * from Stock Where SubType='GT' And Code like 'Scrap%' and Qty>0 and Store='" + mGodown + "' and Wonumber IN ('" + txtprodwonumber.text + "') Order by ProcessStage desc,touchvalue desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsworkorder.RecordCount < 1 Then
            rsworkorder.Close
            'If mPassCycle = "Y" Then
                rsworkorder.Open "select * from workorder where Branch = '" + gBranch + "' and yearcode+type+prefix+srl IN ('" + txtprodwonumber.text + "')", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            'Else
            '    rsworkorder.Open "select * from workorderStk where yearcode+type+prefix+srl in ('" + txtprodwonumber.text + "')", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            'End If
        End If
    End If
    If rsworkorder.EOF = False Then
        cmbitemcode.text = rsworkorder.Fields("code")
        'rsItemCode.MoveFirst
        'rsItemCode.Find ("code='" + rsworkorder.Fields("code") + "'")
        'If rsItemCode.EOF = False Then
        '    cmbitemname.text = rsItemCode.Fields("name")
        '    lblunit.Caption = rsItemCode.Fields("unit")
        'End If
        cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + rsworkorder!Code + "'")
        lblunit.Caption = FindValue("Select IsNull(Unit,'') from ItemMaster where Code='" + rsworkorder!Code + "'")
        mGodown = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbgodown.text + "' and Branch='" + gBranch + "'")
        
        Call cmbitemcode_LostFocus
        Call allocation.GetData(rsworkorder.Fields("code"))
        Call allocation.PickDataFromTable(rsworkorder)
        
        Dim mQty As Double, mqty2 As Double
        
        If InStr(1, rsworkorder.Fields("Code"), "SCRAP") <> 0 Then
        
            mQty = FindValue("Select Isnull(Sum(Qty),0) from Stock Where Branch = '" + gBranch + "' and Code like 'Scrap%' and Wasteflag  <>'L' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')")
            mqty2 = FindValue("Select Isnull(Sum(Qty2),0) from Stock Where Branch = '" + gBranch + "' and Code like 'Scrap%' and Wasteflag  <>'L' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')")
            
            Call txtqty.GetData(Val(mQty))
            Call txtqty2.GetData(Val(mqty2))
        Else
            If UCase(gType) = "GM2" Then
                mQty = FindValue("Select Isnull(Sum(Qty),0) from Stock Where Branch = '" + gBranch + "' and Code not like 'Scrap%' and Wasteflag  <>'L' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')")
                mqty2 = FindValue("Select Isnull(Sum(Qty2),0) from Stock Where Branch = '" + gBranch + "' and Code not like 'Scrap%' and Wasteflag  <>'L' and Store='" + mGodown + "' and Wonumber in ('" + txtprodwonumber.text + "')")
                Call txtqty.GetData(Val(mQty))
                Call txtqty2.GetData(Val(mqty2))
            Else
                Call txtqty.GetData(rsworkorder.Fields("qty"))
                Call txtqty2.GetData(rsworkorder.Fields("qty2"))
            End If
        End If
        
        'If rsworkorder.Fields("Wasteflag") = "R" Then
            'Comment this for compile Normal transfer exe
            'mQty = FindValue("Select Isnull(Sum(Qty),0) from Stock Where Code not like 'Scrap%' and Wasteflag =  '' and SubType ='MP' and Wonumber in ('" + txtprodwonumber.text + "')")
            'mqty2 = FindValue("Select Isnull(Sum(Qty2),0) from Stock Where Code not like 'Scrap%' and Wasteflag  = '' and SubType='MP' and Wonumber in ('" + txtprodwonumber.text + "')")
            
            
            'Call txtqty.GetData(Val(mQty))
            'Call txtqty2.GetData(Val(mqty2))
            
        If InStr(1, rsworkorder.Fields("Code"), "SCRAP") <> 0 Then
            OptRL.Value = False
        Else
        '    OptRL.Value = True
        End If
        'Else
        OptRL.Value = False
        'End If
        
        If gCompany = "SURAJ" Then
            For i = 0 To cmbunit2.ListCount - 1
                cmbunit2.ListIndex = i
                If cmbunit2.text = "Pcs" Then
                    Exit For
                End If
            Next
            
            'lblCycle.Caption = FindValue("select F022 from AddonWo where yearcode+type+prefix+srl='" + txtprodwonumber.text + "'")
            mGodown = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbgodown.text + "' and Branch='" + gBranch + "'")
            CnnDatabase.Execute "Select getdate()"
            lblCycle.Caption = FindValue("select IsNUll(Max(ProcessStage),0) from Stock where Branch = '" + gBranch + "' and WoNumber in ('" + txtprodwonumber.text + "') and Store='" + mGodown + "'")
            If Val(lblCycle.Caption) = 0 Then lblCycle.Caption = "1"
            If mtype = "GTX" Or mtype = "GPX" Then lblCycle.Caption = Val(lblCycle.Caption) + 1
        End If
        allocation.GridEnable False
    End If
    rsworkorder.Close
End Function
Public Function PickWorkOrder1()
    allocation.GridEnable True
    If txtWonumber.text = "" Then Exit Function
    mWONo = txtWonumber.text
    mGodown = FindValue("Select IsNull(Code,'') from Stores where name='" + cmbgodown.text + "'")
    Dim mFindDoc As String
    'mfinddoc = FindValue("select yearcode+'  '+type+srl from stock where subtype='GT' and wonumber='" + txtWonumber.text.text + "' and type='" + mType + "'")
    If mFindDoc <> "" Then
        MsgBox "Dear " + gUser + ", Material already transfer against this work order in doc.no." + mFindDoc, vbOKOnly + vbInfoBackground
        txtWonumber.text = ""
        Exit Function
    End If
    
    Dim mPassCycle As String
    'mPassCycle = FindValue("select IsNull(F023,'') from AddonWo where yearcode+type+prefix+srl in (" + txtWonumber.text + ")")
    'txtbatch.text = FindValue("select IsNull(F020,'') from AddonWo where yearcode+type+prefix+srl='" + txtWonumber.text.text + "'")
    txtbatch.text = FindValue("Select IsNull(F020,'') from AddonWo where yearcode+type+prefix+srl in (" + txtWonumber.text + ")")
    'mPassCycle = "Y"
    Dim rsworkorder As New ADODB.Recordset
    rsworkorder.CursorLocation = adUseClient
    'rsworkorder.Open "Select * from Stock where SubType='MP' and Qty>0 and Store='" + mGodown + "' and Wonumber ='" + txtWonumber.text.text + "' order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    
    
    'If mGodown = "100005" Or mGodown = "100008" Or mGodown = "100004" Or mGodown = "100012" Then
    '    rsworkorder.Open "select * from workorderStk where yearcode+type+prefix+srl in (" + txtWonumber.text + ")", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    'Else
        If Len(txtWonumber.text) > 16 Then
            'This is for Wastage
            'rsworkorder.Open "Select * from Stock where SubType='MP' and Qty>0 and Store='" + mGodown + "' and Wonumber in (" + txtWonumber.text + ") And Wasteflag = 'W' order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            rsworkorder.Open "Select * from Stock where SubType='MP' and Qty>0 and Store='" + mGodown + "' and Wonumber in (" + txtWonumber.text + ") And Wasteflag<>'W' order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            'This is for Wastage
            'rsworkorder.Open "Select * from Stock where SubType='MP' and Qty>0 and Store='" + mGodown + "' and Wonumber in (" + txtWonumber.text + ") And Wasteflag = 'W' order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            rsworkorder.Open "Select * from Stock where SubType='MP' and Qty>0 and Store='" + mGodown + "' and Wonumber in (" + txtWonumber.text + ")  And Wasteflag<>'W'  order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
        If rsworkorder.RecordCount < 1 Then
            rsworkorder.Close
            rsworkorder.Open "Select * from Stock where SubType='GT' and Qty>0 and Store='" + mGodown + "' and Wonumber IN (" + txtWonumber.text + ") order by ProcessStage desc,touchvalue desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            If rsworkorder.RecordCount < 1 Then
                rsworkorder.Close
                If mPassCycle = "Y" Then
                    rsworkorder.Open "select * from workorder where yearcode+type+prefix+srl IN (" + txtWonumber.text + ")", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
                Else
                    rsworkorder.Open "select * from workorderStk where yearcode+type+prefix+srl in (" + txtWonumber.text + ")", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
                End If
            End If
        End If
    'End If
    If rsworkorder.EOF = False Then
        cmbitemcode.text = rsworkorder.Fields("code")
        'rsItemCode.MoveFirst
        'rsItemCode.Find ("code='" + rsworkorder.Fields("code") + "'")
        'If rsItemCode.EOF = False Then
        '    cmbitemname.text = rsItemCode.Fields("name")
        '    lblunit.Caption = rsItemCode.Fields("unit")
        'End If
        
        cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + rsworkorder!Code + "'")
        lblunit.Caption = FindValue("Select IsNull(Unit,'') from ItemMaster where Code='" + rsworkorder!Code + "'")
        mGodown = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbgodown.text + "' and Branch='" + gBranch + "'")
        Call cmbitemcode_LostFocus
        Call allocation.GetData(rsworkorder.Fields("code"))
        Call allocation.PickDataFromTable(rsworkorder)
        
        Dim TQty As Double, tQty2 As Double
        If Right(rsworkorder!SubType, 1) = "WO" Then TQty = FindValue("Select Isnull(Qty,0) from WorkOrder where yearcode+type+prefix+srl IN (" + txtWonumber.text + ")")
        If Right(rsworkorder!SubType, 1) = "WO" Then tQty2 = FindValue("Select Isnull(Qty2,0) from WorkOrder where yearcode+type+prefix+srl IN (" + txtWonumber.text + ")")
        If Val(TQty) <> 0 Then
            Call txtqty.GetData(TQty)
            Call txtqty2.GetData(tQty2)
        Else
            Call txtqty.GetData(rsworkorder.Fields("Qty"))
            Call txtqty2.GetData(rsworkorder.Fields("Qty2"))
        End If
        If gCompany = "SURAJ" Then
            For i = 0 To cmbunit2.ListCount - 1
                cmbunit2.ListIndex = i
                If cmbunit2.text = "Pcs" Then
                    Exit For
                End If
            Next
            
            'lblCycle.Caption = FindValue("select F022 from AddonWo where yearcode+type+prefix+srl='" + txtWonumber.text.text + "'")
            mGodown = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbgodown.text + "' and Branch='" + gBranch + "'")
            CnnDatabase.Execute "Select getdate()"
            lblCycle.Caption = FindValue("select IsNUll(Max(ProcessStage),0) from Stock where WoNumber in (" + txtWonumber.text + ") and Store='" + mGodown + "'")
            If Val(lblCycle.Caption) = 0 Then lblCycle.Caption = "1"
            ComboDataSelect cmbunit2, rsworkorder.Fields("Unit2")
            
            If mtype = "GTX" Or mtype = "GPX" Then lblCycle.Caption = Val(lblCycle.Caption) + 1
        End If
        allocation.GridEnable False
    End If
    rsworkorder.Close
End Function

Private Sub txtqty2_LostFocus()
'    If txtqty.text = 0 Then Call allocation.UnitConvertion(cmbitemcode.text, mtype, mprefix, msrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, False)
End Sub

Private Sub txtquickprod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then If cmdprodadd.Enabled = True Then cmdprodadd.SetFocus
End Sub
Private Sub txtquickprod_LostFocus()
    If txtquickprod.text = "" Or Mid(txtquickprod.text, 1, 1) <> ":" Then Exit Sub
    
    If mDefaultStore = "" Then
        MsgBox "Default store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mStore As String
    mStore = FindValue("Select IsNull(Code,'') From Stores where Name='" + cmbToGodown.text + "'")
    If mStore = "" Then
        MsgBox "To Store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If txtquickprod.text <> "" Then
        mBatch = Mid(txtquickprod.text, 2, Len(txtquickprod.text) - 1)
        
        If FindValue("Select IsNull(Batch,'') from " + mTempStock + " where Batch='" + mBatch + "'") = mBatch Then
            MsgBox "This Batch is already selected", vbOKOnly + vbInformation
            Exit Sub
        End If
        mSno = FindValue("Select max(IsNull(Sno,'')) From " + mTempStock)
        Dim mBatchQty As Currency, mBatchQty2 As Currency, rsStk As New ADODB.Recordset
        mBatchQty = Val(FindValue("select IsNull(sum(qty),0) as qty from stock where store='" + mDefaultStore + "' and batch='" + mBatch + "' and NotinStock=0 "))
        mBatchQty2 = Val(FindValue("select IsNull(sum(qty2),0) as qty from stock where store='" + mDefaultStore + "' and batch='" + mBatch + "' and NotinStock=0 "))
        If mBatchQty > 0 Then
            OpenRsAdd rsStock, mTempStock, ""
            OpenRsView rsStk, "Stock", "batch='" + mBatch + "' And Store='" + mDefaultStore + "' And NotInStock=0 And Qty>0 order by touchvalue desc"
            With rsStock
                If rsStk.EOF = False Then
                    rsStk.MoveFirst
                    For i = 1 To 2
                        mSno = FindSno(mSno)
                        rsStock.AddNew
                        Call NullValueChange(rsStock)
                        RecordSetCopy rsStock, rsStk
                        
                        !Yearcode = gYearcode
                        !MainType = "IV"
                        !SubType = "GT"
                        !Type = mtype
                        !Prefix = mprefix
                        !srl = msrl
                        !Branch = gBranch
                        !Code = rsStk!Code
                        !Shift = Val(cmbshift.text)
                        !QCRequire = FindValue("Select IsNull(QAReqd,0) from ItemMaster where Code='" + rsStk!Code + "'")
                        
                        If i = 1 Then
                            !sno = mSno
                            !Party = mStore
                            !Store = mDefaultStore
                            !Qty = mBatchQty * -1
                            '!Qty2 = rsStk!Qty2 * -1
                            !Qty2 = mBatchQty2 * -1
                            !agreementnumber = "{"
                        Else
                            !Party = mDefaultStore
                            !sno = mSno
                            !Store = mStore
                            !Qty = mBatchQty
                            '!Qty2 = !Qty2
                            !Qty2 = mBatchQty2
                            !agreementnumber = "}"
                        End If
                        !Amt = Round(!Qty * !Rate, 2)
                        
                        !zQty = Trim(Str(Val(!Qty)))
                        !Batch = mBatch
                        !Pending = !Qty
                        '------------'Added By Ritesh on 11-Jul-2011
                        Dim agtype As String
                        agtype = FindValue("Select AuthReq from Doctypes where code = '" + mtype + "' ")
                        If agtype = True Then
                           !authorise = "N00"
                           !QCDone = 0
                           !notinstock = 1
                        Else
                           !authorise = "A01"
                           !QCDone = 1
                           !notinstock = 0
                        End If
                        
                        !authids = gUser
                        !Wonumber = txtWonumber.text
                        
                        .Update
                    Next
                End If
            End With
            rsStock.Close
            rsStk.Close
        Else
            MsgBox "Dear " + gUser + "," + Chr(13) + "Batch Not Found", vbOKOnly + vbInformation
        End If
        Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
        'Added on 07-Jan-2012 by Ritesh
        gridproduct.TopRow = gridproduct.Rows - 1
        cmbitemcode.Locked = True
        txtquickprod.text = ""
    End If
    txtquickprod.text = ""
    txtquickprod.SetFocus
End Sub

Private Sub txtquickprod_Validate(Cancel As Boolean)
    If txtquickprod.text = "" Or Mid(txtquickprod.text, 1, 1) <> ":" Then Exit Sub
    
    If mDefaultStore = "" Then
        MsgBox "Default store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mStore As String
    mStore = FindValue("Select IsNull(Code,'') From Stores where Name='" + cmbToGodown.text + "'")
    If mStore = "" Then
        MsgBox "To Store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If txtquickprod.text <> "" Then
        mBatch = Mid(txtquickprod.text, 2, Len(txtquickprod.text) - 1)
        
        If FindValue("Select IsNull(Batch,'') from " + mTempStock + " where Batch='" + mBatch + "'") = mBatch Then
            MsgBox "This Batch is already selected", vbOKOnly + vbInformation
            Exit Sub
        End If
        mSno = FindValue("Select max(IsNull(Sno,'')) From " + mTempStock)
        Dim mBatchQty As Currency, mBatchQty2 As Currency, rsStk As New ADODB.Recordset
        mBatchQty = Val(FindValue("select IsNull(sum(qty),0) as qty from stock where store='" + mDefaultStore + "' and batch='" + mBatch + "' and NotinStock=0 "))
        mBatchQty2 = Val(FindValue("select IsNull(sum(qty2),0) as qty from stock where store='" + mDefaultStore + "' and batch='" + mBatch + "' and NotinStock=0 "))
        If mBatchQty > 0 Then
            OpenRsAdd rsStock, mTempStock, ""
            OpenRsView rsStk, "Stock", "batch='" + mBatch + "' And Store='" + mDefaultStore + "' And NotInStock=0 And Qty>0 order by touchvalue desc"
            With rsStock
                If rsStk.EOF = False Then
                    rsStk.MoveFirst
                    For i = 1 To 2
                        mSno = FindSno(mSno)
                        rsStock.AddNew
                        Call NullValueChange(rsStock)
                        RecordSetCopy rsStock, rsStk
                        
                        !Yearcode = gYearcode
                        !MainType = "IV"
                        !SubType = "GT"
                        !Type = mtype
                        !Prefix = mprefix
                        !srl = msrl
                        !Branch = gBranch
                        !Code = rsStk!Code
                        !Shift = Val(cmbshift.text)
                        !QCRequire = FindValue("Select IsNull(QAReqd,0) from ItemMaster where Code='" + rsStk!Code + "'")
                        
                        If i = 1 Then
                            !sno = mSno
                            !Party = mStore
                            !Store = mDefaultStore
                            !Qty = mBatchQty * -1
                            '!Qty2 = rsStk!Qty2 * -1
                            !Qty2 = mBatchQty2 * -1
                            !agreementnumber = "{"
                        Else
                            !Party = mDefaultStore
                            !sno = mSno
                            !Store = mStore
                            !Qty = mBatchQty
                            '!Qty2 = !Qty2
                            !Qty2 = mBatchQty2
                            !agreementnumber = "}"
                        End If
                        !Amt = Round(!Qty * !Rate, 2)
                        
                        !zQty = Trim(Str(Val(!Qty)))
                        !Batch = mBatch
                        !Pending = !Qty
                        '------------'Added By Ritesh on 11-Jul-2011
                        Dim agtype As String
                        agtype = FindValue("Select AuthReq from Doctypes where code = '" + mtype + "' ")
                        If agtype = True Then
                           !authorise = "N00"
                           !QCDone = 0
                           !notinstock = 1
                        Else
                           !authorise = "A01"
                           !QCDone = 1
                           !notinstock = 0
                        End If
                        
                        !authids = gUser
                        !Wonumber = txtWonumber.text
                        
                        .Update
                    Next
                End If
            End With
            rsStock.Close
            rsStk.Close
        Else
            MsgBox "Dear " + gUser + "," + Chr(13) + "Batch Not Found", vbOKOnly + vbInformation
        End If
        Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
        gridproduct.TopRow = gridproduct.Rows - 1
    End If
    txtquickprod.text = ""
    txtquickprod.SetFocus
End Sub

Private Sub txtrate_LostFocus()
    Call txtamt.GetData(txtrate.text * (txtqty.text / IIf(Val(txtper.text) = 0, 1, (txtper.text))))
End Sub

Private Sub prodaddon_addonaccept()
    'prodaddon.Visible = False
    'Call lockcontroltagwise(frmgoodstrn, True, "PROD")
End Sub

Private Sub prodaddon_addondiscard()
    'prodaddon.Visible = False
    'Call lockcontroltagwise(frmgoodstrn, True, "PROD")
End Sub

Private Function GetDataEdit()
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from stock where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        Call DateDoc.getdate(rsStock!Docdate)
        txtsrl.text = msrl
    End If
    rsStock.Close
    'cmbshift.text = rsStock!Shift
    CnnDatabase.Execute "insert into " + mTempStock + " select * from stock where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    'ADDED BY RITESH ON 02-JAN-2012
    CnnDatabase.Execute "insert into " + mTempItemAddon + " select * from Addon@D where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    
    CnnDatabase.Execute "insert into " + mtempaddon + " select * from AddonGT where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    
    Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
    
    If Entrymode = "Delete" Then
        cmdprodadd.Enabled = False
        cmdProdDelete.Enabled = False
        cmdprodchange.Enabled = False
        gridproduct.Enabled = False
        cmdSave.Visible = False
        cmdDelete.Visible = True
    End If
    If Entrymode = "Print" Then
        cmdprodadd.Enabled = False
        cmdProdDelete.Enabled = False
        cmdprodchange.Enabled = False
        'gridproduct.Enabled = False
        cmdSave.Enabled = False
    End If
    
End Function

Private Sub txtwonumber_Click()
    'If gCompany = "SURAJ" Then Exit Sub
   ' With frmpickdata
   '     'If gCompany <> "SURAJ" Then
   '         .mMultiSelect = False
   '         .mRepStr = " from workorder as a" & _
   '             " inner join itemmaster on itemmaster.code=a.code" & _
    ''            " Where a.CloseFlag=0" & _
    '            " order by a.docdate,a.type,a.srl"
    '        .mRepCode = "PICKDATA - WORKORDER"
    '        .lblheading.Caption = "Pick from Work Order"
     '       .Tag = "WorkOrder"
    '        .Show vbModal
    '        txtWonumber.text = .Tag
        'End If
   ' End With
   ' Unload frmpickdata
'If gCompany <> "SURAJ" Then Exit Sub
    lblCycle.Caption = ""
    With frmpickdata
        '.mMultiSelect = False
        
        .mMultiSelect = False
        Dim mRit As New ADODB.Recordset
        
            .mRepStr = " from workorder as a"
            .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code "
            If gCompany = "SURAJ" Then
                    If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                        .mRepStr = .mRepStr + " Where Branch = '" + gBranch + "' And a.Type like '%WSL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                        .mRepStr = .mRepStr + " Where Branch = '" + gBranch + "' And a.Type like '%WDL%'"
                    ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                        .mRepStr = .mRepStr + " Where Branch = '" + gBranch + "' And a.Type like '%WML%'"
                    ElseIf InStr(UCase(lblheading.Caption), "WRK") <> 0 Then
                        .mRepStr = .mRepStr + " Where Branch = '" + gBranch + "' And a.Type like '%WPL%'"
                    End If
            End If
        'End If
        'mRit.Close
        
        .mRepStr = frmpickdata.mRepStr + " And Pending > 1 And Docdate > '01-Apr-2014' order by a.docdate,a.type,a.srl"
        .mRepCode = "PICKDATA - WORKORDER"
        .mFormOpen = frmgoodstrn.Name
        .lblheading.Caption = "Pick from Work Order"
        .Tag = "WorkOrder"
        .Show vbModal
        If .Tag <> "" Then
            txtWonumber.text = .Tag
            txtprodwonumber.text = txtWonumber.text
           Dim mFromGodown As String
           Dim mToGodown As String
        End If
           
'           PickWorkOrder1
'           mFromGodown = FindValue("Select Isnull(Code,'') From Stores Where Name = '" + mDefGodown + "' And Branch = '" + gBranch + "'")
'           mToGodown = FindValue("Select Isnull(Code,'') From Stores Where Name = '" + mDefGodownTo + "' And Branch = '" + gBranch + "'")
'            Dim mWoParent As String, mLotCount As New ADODB.Recordset
'            'mWoParent = FindValue("Select Isnull(Woparent,'') From Workorder Where Yearcode+Type+Prefix+Srl In (" + txtwonumber.text + ")")
'            msqlstr = "Select * from Workorder Where Yearcode+Type+Prefix+Srl in (" + txtWonumber.text + ")"
'          mLotCount.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
'                Do While mLotCount.EOF <> True
'                   rsStock.CursorLocation = adUseClient
'                   rsStock.Open "select * from " + mTempStock + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
'                    For i = 1 To 2
'                        rsStock.AddNew
'                        Call NullValueChange(rsStock)
'                        rsStock!Yearcode = gYearcode
'                        rsStock!MainType = "IV"
'                        rsStock!SubType = "GT"
'                        rsStock!Type = mtype
'                        rsStock!Prefix = mprefix
'                        rsStock!srl = msrl
'                        rsStock!Branch = gBranch
'                        rsStock!Code = cmbitemcode.text
'                        rsStock!Shift = Val(cmbshift.text)
'                        rsStock!QCRequire = FindValue("Select IsNull(QAReqd,0) from ItemMaster where Code='" + cmbitemcode.text + "'")
'                        rsStock!CurrName = "INR"
'                        rsStock!CurrRate = 1
'                        If i = 1 Then
'                            Dim mSno As String, mSnoCheck As String
'                            mSno = FindValue("Select Max(Isnull(Sno,'')) From " + mTempStock + "")
'                           If mSno = "" Then
'                               mSno = "00001"
'                           End If
'                           mSnoCheck = FindData("" + mTempStock + "", "Sno", "Sno='" + mSno + "'")
'                            If mSnoCheck <> "" Then
'                                mSno = FindSno(mSno)
'                            Else
'                                mSno = mSno
'                            End If
'                            rsStock!sno = mSno
'                            rsStock!Party = mToGodown
'                            rsStock!Store = IIf(mFromGodown <> "", mFromGodown, "000001")
'                            rsStock!Qty = Round(txtqty.text * -1, 4)
'                            rsStock!Qty2 = txtqty2.text * -1
'                '            rsStock!Qty = Round(mLotCount!Qty * -1, 4)
'                 '           rsStock!Qty2 = mLotCount!Qty2 * -1
'                            rsStock!Amt = txtamt.text * -1
'                            rsStock!agreementnumber = "{"
'                        Else
'                            mSno = FindSno(mSno)
'                            rsStock!Party = mFromGodown
'                            rsStock!sno = mSno
'                            rsStock!Store = IIf(mToGodown <> "", mToGodown, "000001")
'                            rsStock!Qty = Round(txtqty.text, 4)
'                            rsStock!Qty2 = txtqty2.text
'                    '        rsStock!Qty = Round(mLotCount!Qty, 4)
'                    '        rsStock!Qty2 = mLotCount!Qty2
'                            rsStock!Amt = txtamt.text
'                            rsStock!agreementnumber = "}"
'                        End If
'
'                        rsStock!Unit = lblunit.Caption
'                        If cmbunit2.Visible = True And cmbunit2.text <> "" Then rsStock!Unit2 = cmbunit2.text
'                        rsStock!PerUnit = lblunit.Caption
'                        rsStock!Rate = txtrate.text
'                        rsStock!unitRate = Val(txtrate.text)
'                        rsStock!rateper = txtper.text
'                        rsStock!Unit2 = cmbunit2.text
'                        rsStock!Narr = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
'                        rsStock!notinstock = 0
'                        rsStock!zQty = Trim(Str(Val(txtqty.text)))
'                        rsStock!Batch = IIf(txtbatch.text <> "", txtbatch.text, "")
'                        rsStock!mfgdate = datemfg.mDocDate
'                        rsStock!ExpDate = dateexpiry.mDocDate
'                        rsStock!Chlndate = DateDoc.mDocDate
'                        ''.Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
'                        rsStock!taxable = txtamt.text
'                        rsStock!Pending = 0
'                        ''.Fields("unit2") = IIf(lblunit2.Visible = True, lblunit2.Caption, "")
'
'                        rsStock!authorise = "A01"
'                     '
'                        rsStock!authids = gUser
'                        rsStock!prodate = DateDoc.mDocDate
'                        rsStock!hwserial = gHWSerial
'                        rsStock!hwserial2 = gHWSerial2
'                        rsStock!cancelled = 0
'                        rsStock!FirstSNo = IIf(mRowSel = 1, 1, 0)
'                        rsStock!Wonumber = IIf(txtprodwonumber.text <> "", txtprodwonumber.text, "")
'                        '00101042012WRK        999999'
'                        'If Len(txtWonumber.text) <= 30 Then
'                        Dim mWONumber As String
'                        mWONumber = Mid(txtWonumber.text, 2, (Len(txtWonumber.text) - 2))
'                        'End If
'                        'rsStock!Wonumber = IIf(mWONumber <> "", mWONumber, "")
'                        rsStock!Wonumber = mLotCount!Yearcode + mLotCount!Type + mLotCount!Prefix + mLotCount!srl
'                        rsStock!QCDone = 1
'                        rsStock!ProcessStage = Val(lblCycle.Caption)
'                        rsStock!Unit2 = cmbunit2.text
'                        If gCompany <> "SURAJ" Then
'                            rsStock!IndNumber = txtIndent.text
'                        End If
'                        Call allocation.SaveData(rsStock)
'                        rsStock.Update
'                    Next
'                    rsStock.Close
'                    mLotCount.MoveNext
'                Loop
'                mLotCount.Close
'   Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
'               ' FrameProduct.Visible = False
'        End If
    End With
    Unload frmpickdata
    If mLockProcess = True And Val(lblCycle.Caption) <> 0 Then
         lblCycle.Caption = Val(lblCycle.Caption) + 1
    End If
End Sub

Private Function ParikhBarCodePrint()
    If cmbDesign.ListIndex = -1 Then Exit Function
    
    Dim mPrinter As Printer
    Dim mDesign As String
    Dim mprintername As String
    If cmbDesign.text = "" Then
        MsgBox "Dear " + gUser + ", Barcode design not selected. You can't print Barcode sticker", vbOKOnly + vbInformation
        Exit Function
    End If
    
    mDesign = cmbDesign.text
    If FindValue("SELECT Ltrim(rTrim(Code)) From " + gnTfatSet + ".Dbo.TfatFormats WHERE Code = '" + mDesign + "'") = "" Then Exit Function
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatformats where code='" + mDesign + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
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
        mTopMargin = 100
        mLeftMargin = 100
        mHeader = 0
        mColHeader = Val(Mid(rsDocDesign.Fields("Dividers"), 1, 5))
        mFooter = Val(Mid(rsDocDesign.Fields("Dividers"), 19, 5))
        mEnd = Val(Mid(rsDocDesign.Fields("Dividers"), 25, 5))
        mprintername = rsDocDesign.Fields("DocCond")
        Printer.Orientation = 1
    End If
    rsDocDesign.Close
    
    'Add on 01-01-2011
    If cmbPrinter.ListIndex <> -1 Then mprintername = cmbPrinter.text
    
    For Each mPrinter In Printers
        If mPrinter.DeviceName = mprintername Then
           Set Printer = mPrinter
        End If
    Next
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + mDesign + "' and y1<" + Trim(Str(mColHeader)) + " Order by x1,y1", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from " + mTempStock + " a" & _
            " inner join itemmaster on itemmaster.code=a.code" & _
            " left outer join " + mTempItemAddon + " as b on b.sno=a.sno" & _
            " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'" & _
            " where a.sno='" + mSno + "' and a.Qty<0"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

Private Function PrintVoucher(xyearcode As String, xtype As String, xprefix As String, xsrl As String, xdesignname As String)
    Dim rsDocDesign As New ADODB.Recordset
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
        mBase1 = "Stock"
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
        msqlstr = msqlstr + " left outer join addonGT on addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " left outer join addon@D on addon@D.yearcode=stock.yearcode and addon@D.type=stock.type and addon@D.prefix=stock.prefix and addon@D.srl=stock.srl And Addon@D.Sno = Stock.Sno "
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "'"
        msqlstr = msqlstr + " order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonGT on addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " left outer join addon@D on addon@D.yearcode=stock.yearcode and addon@D.type=stock.type and addon@D.prefix=stock.prefix and addon@D.srl=stock.srl And Addon@D.Sno = Stock.Sno "
        'msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "'  order by stock.sno"
        'Added on 23-Dec-2011 By Ritesh
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "'  " + IIf(gSubtype = "GT", " And Stock.Qty>0 ", "") + " order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Body Part Print
    Dim rsData As New ADODB.Recordset
    Dim mtop As Integer
    mbodylinetop = 0
    mtop = 0
    mxTop = 0
    mtopbody = 0
    rsData.CursorLocation = adUseClient
    If InStr(xdesignname, "BARCODE") <> 0 Then
        rsData.Open "select * from stock where yearcode='" + xyearcode + "' and  type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "' And Qty>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    'Added on 23-Dec-2011 By Ritesh
    ElseIf gSubtype = "GT" And InStr(xdesignname, "BARCODE") = 0 Then
        rsData.Open "Select * from stock where Stock.yearcode='" + xyearcode + "' and  Stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and Stock.srl='" + xsrl + "' And Qty>0 order by Stock.sno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "Select * from stock where Stock.yearcode='" + xyearcode + "' and  Stock.type='" + xtype + "' and Stock.prefix='" + xprefix + "' and Stock.srl='" + xsrl + "' order by Stock.sno", CnnDatabase, adOpenStatic, adLockReadOnly
        'rsData.Open "select * from stock where yearcode='" + xyearcode + "' and  type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "' And Qty > 0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
            msqlstr = " from stock"
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
            msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("YearCode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
            msqlstr = msqlstr + " where  stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "' order by stock.sno"
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                mtop = 0
                
                PageBreak xyearcode, xtype, xprefix, xsrl, xdesignname
                
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from stock"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
                msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
                msqlstr = msqlstr + " where  stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "' order by stock.sno"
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
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonGT on addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

Private Sub PageBreak(xyearcode As String, xtype As String, xprefix As String, xsrl As String, xdesignname As String)
    Dim rsDocDesign As New ADODB.Recordset
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonGT on addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.NewPage
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonGT on addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonGT on addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Sub

Public Function PickIndent()
    allocation.GridEnable True
    txtProdIndent.text = txtIndent.text
    mIndentNo = txtProdIndent.text
    mGodown = FindValue("Select IsNull(Code,'') from Stores where name='" + cmbgodown.text + "'")
    Dim mFindDoc As String
    'mfinddoc = FindValue("select yearcode+'  '+type+srl from stock where subtype='GT' and wonumber='" + txtprodwonumber.text + "' and type='" + mType + "'")
    If mFindDoc <> "" Then
        MsgBox "Dear " + gUser + ", Material already transfer against this work order in doc.no." + mFindDoc, vbOKOnly + vbInfoBackground
        txtprodwonumber.text = ""
        Exit Function
    End If
    
    
    Dim rsStk As New ADODB.Recordset
    rsStk.CursorLocation = adUseClient
    OpenRsAdd rsStock, mTempStock, ""
    rsStk.Open "Select * from IndentStk where IndTo ='" + mDefaultStore + "' and Yearcode+Type+Prefix+Sno+Srl in ('" + txtIndent.text + "')", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStk.EOF = False Then
       rsStk.MoveFirst
        Do While rsStk.EOF <> True
              'If rsStk.EOF = False Then
                  'rsStk.MoveFirst
                  For i = 1 To 2
                        mSno = FindSno(mSno)
                        With rsStock
                        rsStock.AddNew
                        Call NullValueChange(rsStock)
                        'RecordSetCopy rsStock, rsStk
                        !MainType = "IV"
                        !SubType = "GT"
                        !Type = mtype
                        !Prefix = mprefix
                        !Yearcode = gYearcode
                        !srl = msrl
                        !Branch = gBranch
                        !Code = rsStk!Code
                        !Docdate = DateDoc.mDocDate
                        !QCRequire = FindValue("Select IsNull(QAReqd,0) from ItemMaster where Code='" + rsStk!Code + "'")
                        !Unit = "Kgs"
                        !IndNumber = rsStk!Yearcode + rsStk!Type + rsStk!Prefix + rsStk!sno + rsStk!srl
                        txtProdIndent.text = !IndNumber
                        !Wonumber = rsStk!Wonumber
                        txtprodwonumber.text = !Wonumber
                        
                        Dim mTQty2 As String
                        mTQty2 = FindValue("Select Isnull(Sum(Qty2),0) from Stock Where IndNumber = '" + txtProdIndent.text + "' And Qty > 0 And Subtype ='GT'")
                        If Val(mTQty2) <> 0 Then
                            mTQty2 = Val(rsStk!Qty2) - Val(mTQty2)
                        Else
                            mTQty2 = Val(rsStk!Qty2)
                        End If
                        If i = 1 Then
                            !sno = mSno
                            If mDefaultStoreTo = "" Then
                                !Party = FindValue("Select Isnull(Code,'') from Stores Where Branch = '" + gBranch + "' And Name = '" + cmbgodownto.text + "'")
                            Else
                                !Party = mDefaultStoreTo
                            End If
                            !Store = mDefaultStore
                            !Qty = Round(rsStk!Pending * -1, 2)
                            !Qty2 = Round(mTQty2 * -1, 2)
                            '!Qty2 = Round(rsStk!Qty2 * -1, 2)
                        Else
                            !Party = mDefaultStore
                            !sno = mSno
                            If mDefaultStoreTo = "" Then
                                !Party = FindValue("Select Isnull(Code,'') from Stores Where Branch = '" + gBranch + "' And Name = '" + cmbgodownto.text + "'")
                            Else
                                !Store = mDefaultStoreTo
                            End If
                            !Qty = Round(rsStk!Pending, 2)
                            '!Qty2 = Round(rsStk!Qty2, 2)
                            !Qty2 = Round(mTQty2, 2)
                           
                        End If
                        !Amt = Round(!Qty * !Rate, 2)
                        
                        !zQty = Trim(Str(Val(!Qty)))
                        !Pending = !Qty
                        '------------'Added By Ritesh on 11-Jul-2011
                        Dim agtype As String
                        agtype = FindValue("Select AuthReq from Doctypes where code = '" + mtype + "' ")
                        If agtype = True Then
                           !authorise = "N00"
                           !QCDone = 0
                           !notinstock = 1
                        Else
                           !authorise = "A01"
                           !QCDone = 1
                           !notinstock = 0
                        End If
                        !authids = gUser
                        '!Wonumber = Mid(txtWoNumber.text, 2, Len(Val(txtWoNumber.text) - 1))
                        If UCase(gCompany) = "SURAJ" Then
                            !xThk = rsStk!xThk
                            '!xWidth = rsStk!xWidth
                            !xGrade = rsStk!xGrade
                            !xOd = rsStk!xOd
                            !xNoi = rsStk!xNoi
                            !xSpec = rsStk!xSpec
                            !xLength = rsStk!xLength
                            !xWFI = rsStk!xWFI
                            If rsStk!Unit2 <> "" Then
                               mUnit2Rit = rsStk!Unit2
                               !Unit2 = rsStk!Unit2
                            End If
                        End If
                       .Update
                       FrmItemAddon.mItemCode = rsStk!Code
                       FrmItemAddon.mSno = rsStk!sno
                       FrmItemAddon.SetData
                       FrmItemAddon.TempSaveData
                    End With
                 Next
            rsStk.MoveNext
          Loop
        End If
          rsStock.Close
          FrmAddon.SetData
          'FrmAddon.PickData
          rsStk.Close
        Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
End Function

