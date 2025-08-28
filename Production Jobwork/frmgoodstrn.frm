VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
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
      Height          =   7815
      Left            =   1560
      TabIndex        =   48
      Top             =   840
      Visible         =   0   'False
      Width           =   10335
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
         Top             =   6480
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
         Top             =   3480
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
         Top             =   5160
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
         Left            =   3480
         TabIndex        =   67
         Tag             =   "PROD"
         Top             =   3960
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   1800
         TabIndex        =   61
         Top             =   3360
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
         Begin SSLProd.datecontrol dateexpiry 
            Height          =   315
            Left            =   6480
            TabIndex        =   63
            Top             =   0
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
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
         Top             =   7200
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
         Top             =   1680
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
         Top             =   7200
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
         Top             =   720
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
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   55
         Tag             =   "PROD"
         Top             =   1200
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
         Top             =   5640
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
         Top             =   2760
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
         Top             =   2160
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
         Top             =   2760
         Width           =   3615
      End
      Begin VB.TextBox txtIndNoProd 
         Height          =   375
         Left            =   8880
         TabIndex        =   50
         Top             =   5160
         Visible         =   0   'False
         Width           =   975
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
         Top             =   7200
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
         Top             =   4560
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtper 
         Height          =   375
         Left            =   4680
         TabIndex        =   74
         Tag             =   "PROD"
         Top             =   4560
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtrate 
         Height          =   375
         Left            =   1800
         TabIndex        =   75
         Tag             =   "PROD"
         Top             =   4560
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtqty2 
         Height          =   375
         Left            =   7200
         TabIndex        =   76
         Tag             =   "PROD"
         Top             =   3960
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtconverter 
         Height          =   375
         Left            =   4680
         TabIndex        =   77
         Tag             =   "PROD"
         Top             =   3960
         Visible         =   0   'False
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtqty 
         Height          =   375
         Left            =   1800
         TabIndex        =   78
         Tag             =   "PROD"
         Top             =   3960
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin VB.Shape Shape1 
         Height          =   7815
         Left            =   0
         Top             =   0
         Width           =   10335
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
         Top             =   6480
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
         Top             =   6480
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
         Left            =   4680
         TabIndex        =   97
         Top             =   720
         Width           =   855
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
         Top             =   720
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
         Top             =   1200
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
         Top             =   1680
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
         Top             =   3360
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
         Top             =   3960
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
         Top             =   4560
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
         Top             =   5640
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
         Top             =   2160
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
         Top             =   2760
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
         Top             =   4560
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
         Top             =   5160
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
         Top             =   4560
         Width           =   1215
      End
      Begin VB.Label labelqty 
         BackStyle       =   0  'Transparent
         Caption         =   "Qty."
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
         Left            =   6360
         TabIndex        =   82
         Top             =   3960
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
         Top             =   2760
         Width           =   1455
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   10320
         Y1              =   7035
         Y2              =   7035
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
      Left            =   5400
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
      Left            =   9840
      Style           =   2  'Dropdown List
      TabIndex        =   44
      Top             =   1680
      Width           =   2415
   End
   Begin SSLProd.printdoc PrintDoc 
      Height          =   3735
      Left            =   12240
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
      Left            =   5400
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
      Left            =   8400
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
      Left            =   5400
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
      Left            =   5400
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
      Left            =   10920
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
         ContainerID     =   723436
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
         ContainerID     =   723436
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
         ContainerID     =   723436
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
         ContainerID     =   723436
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
         ContainerID     =   723436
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
      Left            =   10920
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
      Left            =   1440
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
      Left            =   1440
      TabIndex        =   1
      Top             =   720
      Width           =   1695
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridproduct 
      Height          =   4335
      Left            =   240
      TabIndex        =   5
      Top             =   2640
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   7646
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
      ContainerID     =   198630
   End
   Begin VB.Line Line2 
      X1              =   3240
      X2              =   3240
      Y1              =   480
      Y2              =   2640
   End
   Begin VB.Label LblQty2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total 2nd Qty"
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
      Left            =   6720
      TabIndex        =   101
      Top             =   7320
      Width           =   2415
   End
   Begin VB.Label LblQty 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total Qty"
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
      Left            =   4200
      TabIndex        =   100
      Top             =   7320
      Width           =   2415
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
      Left            =   3600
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
      Left            =   8760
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
      Left            =   3600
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
      Left            =   7440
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
      Left            =   3600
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
      Left            =   3600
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
      Left            =   9960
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
      Left            =   9960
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
    Public mYearCode As String
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    Public EntryMode As String
    Public mParty As String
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
    Dim mX As Integer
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
    Dim mTableStk As String, mBatch As String, mWONo As String, mSendUnit As String
    Public mTempItemAddon As String
    'Private Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
Private Sub addon_addonaccept()
    addon.Visible = False
End Sub

Private Sub cmbgodown_LostFocus()
    lblstock.Caption = GetStock(cmbItemCode.text, cmbGodown.text, "")
End Sub

Private Sub cmbitemcode_Change()
    If txtbatch.text <> "" Then Exit Sub
End Sub

Private Sub cmbitemcode_Click()
    FrmItemAddon.mItemCode = cmbItemCode.text
    FrmItemAddon.mSno = txtsno.text
    FrmItemAddon.SetData

    If txtbatch.text <> "" Then Exit Sub
End Sub

Private Sub cmbitemcode_LostFocus()
    FrmItemAddon.mItemCode = cmbItemCode.text
    FrmItemAddon.mSno = txtsno.text
    FrmItemAddon.SetData
    
    lblstock.Caption = GetStock(cmbItemCode.text, cmbGodown.text, "")
    'Dim mFindSecond As String
    'mFindSecond = FindValue("select unit1code from unitconversion where code='" + cmbItemCode.text + "'")
    'If mFindSecond <> "" Then
    '    Call comboboxaddfromdata(cmbunit2, "select unit1code from unitconversion where code='" + cmbItemCode.text + "'", "unit1code")
    '    txtconverter.Visible = True
    '    txtqty2.Visible = True
    '    labelqty.Visible = True
    '    cmbunit2.Visible = True
    '    cmbunit2.ListIndex = 0
    'Else
    '    txtconverter.Visible = False
    '    txtqty2.Visible = False
    '    labelqty.Visible = False
    '    cmbunit2.Visible = False
    'End If
    Call CheckUnit2(cmbItemCode.text)
End Sub

Private Sub cmbunit2_KeyPress(KeyAscii As Integer)
    cmbunit2.text = ""
End Sub

Private Sub cmdaddon_Click()
    addon.Top = (frmgoodstrn.Height - addon.Height) / 2
    addon.Left = (frmgoodstrn.Width - addon.Width) / 2
    addon.mSno = txtsno.text
    addon.Visible = True
End Sub

Private Sub cmdBatch_Click()
    If cmbItemCode.text = "" Then Exit Sub
    mGodown = FindValue("Select IsNull(Code,'') from Stores where name='" + cmbGodown.text + "' and Branch='" + gBranch + "'")
    If mGodown = "" Then
        MsgBox "Store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    With frmpickdata
        .Tag = "Batch"
        '.mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Store='" + mDefaultStore + "' And NotinStock=0 And Left(WONumber,19)='" + Left(txtwonumber.text, 19) + "' And Right(WONumber,6)='" + Right(txtwonumber.text, 6) + "'  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " Group By Batch,ExpDate,MfgDate,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
        .mRepStr = "Select Batch,Sum(Qty) as Qty,Sum(Qty2) as Qty2 from Stock where Branch='" + gBranch + "' and  Code='" + cmbItemCode.text + "' and Store='" + mGodown + "' And NotinStock=0 Group By Batch  Having(Sum(Qty))>0 Order by Batch"
        .mMultiSelect = False
        .lblheading.Caption = "Pick from Work Order"
        .Show vbModal
        If .Tag <> "" Then
            txtbatch.text = .Tag
            TxtQty.GetData .mQty
            txtqty2.GetData .mqty2
        End If
    End With
    Unload frmpickdata
End Sub

Private Sub cmdcancel_Click()
    frmgoodstrn.txtquickprod.text = ""
    TxtWoNumber.text = ""
    lblQty.Caption = "TOTAL QTY " + " " + "0"
    lblQty2.Caption = "TOTAL 2ND QTY" + " " + "0"
    cmbToGodown.Enabled = True
    TxtWoNumber.Locked = False
    DeleteData mTempStock, ""
    DeleteData mTempItemAddon, ""
    DeleteData mTempAlloc, ""
    Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 inner join stores Stores1 on stores1.code=a.store and stores1.branch=a.branch and a.qty<0 order by sno", gridproduct)
End Sub

Private Sub cmddelete_Click()
    With CnnDatabase
        .BeginTrans
        .Execute "delete from stock where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        .Execute "delete from [addon@d] where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        .Execute "delete from HPCRLabour where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        .Execute "delete from addongt where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        .CommitTrans
    End With
    
    'Update Pending Indent Qty.
    msqlstr = "Update IndentStk set Pending=Qty-" _
        & " IsNull((Select Sum(Qty) From Stock Where Branch='" + gBranch + "' and IndNumber=IndentStk.YearCode+IndentStk.Type+IndentStk.Prefix+IndentStk.Sno+IndentStk.Srl),0)" _
        & " Where YearCode+Type+Prefix+Sno+Srl in (Select IndNumber From " + mTempStock + " Where Qty>0 and Ltrim(Rtrim(IndNumber))<>'')"
    CnnDatabase.Execute msqlstr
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
    With FrmItemAddon
        .mItemCode = cmbItemCode.text
        .mSno = txtsno.text
        .SetData
        .mQty = Val(TxtQty.text)
        .mqty2 = Val(txtqty2.text)
        .mAllocStr = allocation.AllocationValue
        .mAllocWithUpdate = ""
        .Show vbModal
        If .mUpdateQty <> 0 Then TxtQty.text = .mUpdateQty
        If .mUpdateQty2 <> 0 Then txtqty2.text = .mUpdateQty2
        If .mAllocWithUpdate <> "" Then allocation.SetAllocationValue .mAllocWithUpdate
    End With
End Sub

Private Sub cmdprodchange_Click()
    Dim rsAddon1 As New ADODB.Recordset
    mRowSel = gridproduct.RowSel
    mSno = gridproduct.TextMatrix(mRowSel, 1)
    If mSno = "" Then Exit Sub
    Set rsStock = Nothing
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from " + mTempStock + " where sno='" + mSno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    rsAddon1.Open "select * from " + mTempItemAddon + " where sno='" + mSno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        
   ' If rsAddon1.EOF <> True Then
    '    FrmItemAddon.mItemCode = rsStock!Code
   '     FrmItemAddon.mSno = mSno
   '     FrmItemAddon.SetData
    'End If
    
    If rsStock.EOF = False Then
        entrymodep = "Edit"
        Dim mfromgodown As String
        Dim mToGodown As String
        
        mfromgodown = FindValue("select name from stores where code='" + rsStock!Store + "' and branch='" + gBranch + "'")
        mToGodown = FindValue("select name from stores where code='" + rsStock!Party + "' and branch='" + gBranch + "'")
        
        cmbItemCode.text = rsStock!Code
        Call allocation.GetData(cmbItemCode.text)
        
        'rsItemCode.MoveFirst
        'rsItemCode.Find ("code='" + rsStock!code + "'")
        'If rsItemCode.EOF = False Then
        '   cmbitemname.text = rsItemCode.Fields("name")
        'End If
        cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
        'cmbitemcode_LostFocus
        Call CheckUnit2(cmbItemCode.text)
        cmbItemCode.Locked = True
        txtsno.text = rsStock!sno
        cmbGodown.text = mfromgodown
        cmbgodownto.text = IIf(mToGodown <> "", mToGodown, cmbgodownto.ListIndex = 0)
        
        Call TxtQty.GetData(Abs(rsStock!Qty))
        Call txtqty2.GetData(Abs(rsStock!Qty2))
        Call txtamt.GetData(rsStock!Amt)
        lblunit.Caption = rsStock!Unit
        If Trim(rsStock!Unit2) <> "" Then cmbunit2.text = rsStock!Unit2
        Call txtrate.GetData(rsStock!Rate)
        Call txtper.GetData(rsStock!rateper)
        txtprodnarr.text = rsStock!Narr
        Call datemfg.getdate(rsStock!mfgdate)
        Call dateexpiry.getdate(rsStock!ExpDate)
        'Call DateDoc.getdate(rsStock!Chlndate)
        txtprodwonumber.text = rsStock!Wonumber
        Call allocation.editdata(rsStock)
        txtbatch.text = rsStock!Batch
        txtIndNoProd.text = rsStock!IndNumber
        frameproduct.Top = (frmgoodstrn.Height - frameproduct.Height) / 2
        frameproduct.Left = (frmgoodstrn.Width - frameproduct.Width) / 2
        frameproduct.Visible = True
        mSendUnit = FindValue("select SecondUnit from Itemmaster where code='" + rsStock!Code + "'")
        If mSendUnit = True Then
            labelqty.Visible = True
            txtqty2.Visible = True
        Else
            labelqty.Visible = False
            txtqty2.Visible = False
        End If
        If gCompany = "PARIKH" Then cmdbatch.Enabled = False
        
        lblstock.Caption = GetStock(cmbItemCode.text, "", rsStock!Store, allocation.AllocationString)
    End If
    rsStock.Close
End Sub

Private Sub cmdsurajdet_Click()

End Sub

Private Sub cmdProdDelete_Click()
    mSno = gridproduct.TextMatrix(gridproduct.RowSel, 1)
    mBatch = FindValue("Select Batch From " + mTempStock + " Where Sno = '" + mSno + "'")
    DeleteData mTempStock, "", "Batch = '" + mBatch + "'"
    'Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
    Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 inner join stores Stores1 on stores1.code=a.store and stores1.branch=a.branch and a.qty<0 order by sno", gridproduct)
    lblQty.Caption = "TOTAL QTY" + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
    lblQty2.Caption = "TOTAL 2ND QTY" + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
End Sub

Private Sub cmdRejected_Click()
    Dim mToGodown As String
    mGodown = FindValue("Select IsNull(Code,'') from stores where Name='" + cmbGodown.text + "' and Branch='" + gBranch + "'")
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
                        rsStock!chlndate = rsStk!chlndate
                        ''.Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
                        rsStock!Taxable = 0
                        ''.Fields("unit2") = IIf(lblunit2.Visible = True, lblunit2.Caption, "")
                        
                        rsStock!Authorise = "A01"
                        rsStock!AuthIds = gUser
                        rsStock!prodate = DateDoc.mDocDate
                        rsStock!HWSerial = gHWSerial
                        rsStock!HWSerial2 = gHWSerial2
                        rsStock!Cancelled = 0
                        rsStock!FirstSNo = IIf(mRowSel = 1, 1, 0)
                        rsStock!Wonumber = TxtWoNumber.text
                        rsStock!QcDone = 1
                        rsStock!ProcessStage = Val(lblcycle.Caption)
                        rsStock!IssueNo = rsStk!Yearcode + rsStk!Type + rsStk!Prefix + rsStk!sno + rsStk!srl
                        rsStock!Docdate = rsStk!Docdate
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
            frameproduct.Visible = False
            'Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
            Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 inner join stores Stores1 on stores1.code=a.store and stores1.branch=a.branch and a.qty<0 order by sno", gridproduct)
            Call lockcontroltagwise(frmgoodstrn, True, "")
        End If
    End With
    Unload frmpickdata
End Sub

Private Sub datedoc_nextsetfocus()
    DateDoc.GetmDate
    If CheckPeriodLock(mtype, Format(DateDoc.mDate, "dd-mmm-yyyy")) = True Then
        DateDoc.datesetfocus
        cmbToGodown.Enabled = False
        TxtWoNumber.Enabled = False
        txtquickprod.Enabled = False
        cmdSave.Enabled = False
        Exit Sub
    End If
    If Format(DateDoc.mDate, "dd-mmm-yyyy") < Format(Now, "dd-mmm-yyyy") Then
        If CheckBackDateLock(mtype, Format(DateDoc.mDate, "dd-mmm-yyyy")) = True Then
            DateDoc.datesetfocus
            cmbToGodown.Enabled = False
            TxtWoNumber.Enabled = False
            txtquickprod.Enabled = False
            cmdSave.Enabled = False
            Exit Sub
        End If
    End If
    cmbToGodown.Enabled = True
    TxtWoNumber.Enabled = True
    txtquickprod.Enabled = True
    cmdSave.Enabled = True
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
    EntryMode = gEntrymode
    If gEntrymode <> "ADD" Then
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
    Call comboboxaddfromdata(cmbGodown, "select name from stores where branch='" + gBranch + "' order by name", "name")
    
    Call comboboxaddfromdata(cmbgodownto, "select name from stores where branch='" + gBranch + "' " + IIf(mToStore <> "", " And Code in (" + mToStore + ")", "") + "   order by name", "name")
    Call comboboxaddfromdata(cmbItemCode, "select code from itemmaster where flag='L' order by code", "code")
    Call comboboxaddfromdata(cmbitemname, "select name from itemmaster where flag='L' order by name", "name")
    Call comboboxaddfromdata(cmbissuedby, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
    Call comboboxaddfromdata(cmbissuedto, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
    Call comboboxaddfromdata(cmbToGodown, "select name from stores where branch='" + gBranch + "' " + IIf(mToStore <> "", " And Code in (" + mToStore + ")", "") + " order by name", "name")
    If cmbToGodown.ListCount > 0 Then cmbToGodown.ListIndex = 0
    Call txtboxtextblank(frmgoodstrn)
    Call griddataentryheadingset("DataEntry - Goods Transfer", gridproduct)
    
    Call addon.variabledefine(gYearcode, "MP", mtype, mprefix, msrl)
    'Call prodaddon.variabledefine(gYearcode, "@D", mtype, mprefix, msrl)
    Call addon.GetData("MP", mtype)
    'Call prodaddon.GetData("MP", mtype)
    cmbshift.ListIndex = 0
    
    defvartrtype
    mLastItemcode = ""
    mTempStock = TempFileCreate("stock", "")
    mTempItemAddon = TempFileCreate("Addon@D", "")
    mTempAlloc = tempfileallocation
    
    If gCompany = "PARIKH" Then
        lblDesign.Visible = True
        cmbDesign.Visible = True
        comboboxaddfromdata cmbDesign, "Select Distinct Code from " + gnTfatSet + ".Dbo.TfatFormats where subtype='MP' order by code", "Code"
        cmbDesign.ListIndex = -1
        lblCycleHeading.Visible = False
        lblcycle.Visible = False
    End If
    
    DateDoc.periodcheck = "YES"
    lblQty.Caption = "Total Qty : "
    lblQty2.Caption = "Total 2nd Qty : "
    
    If UCase(EntryMode) <> "ADD" Then GetDataEdit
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
    FrmAddon.msubtype = gSubtype
    FrmAddon.mtype = gType
    FrmAddon.SetData
     
End Sub

Private Sub Form_Activate()
    DateDoc.datesetfocus
End Sub
Private Sub allocation_nextsetfocus()
    TxtQty.SetFocus
End Sub
Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If FindValue("Select IsNull(Code,'') from ItemMaster where Code='" + cmbItemCode.text + "'") = cmbItemCode.text Then
            If entrymodep = "Add" Then
                FrmItemAddon.mItemCode = cmbItemCode.text
                FrmItemAddon.mSno = txtsno.text
                FrmItemAddon.SetData
                cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
                Call allocation.GetData(cmbItemCode.text)
                allocation.GetFirstRow
            
            End If
        End If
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
    
    If cmbGodown.text = "" Then
        cmbGodown.SetFocus
        Exit Sub
    End If
    
    If TxtQty.text = 0 Then
        TxtQty.SetFocus
        Exit Sub
    End If
    
    If lblunit.Caption = "" Then
        MsgBox "Dear User, Please check product unit not found", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If cmbgodownto.text = "" Or cmbGodown.text = "" Then
        MsgBox "Dear " + gUser + ", Godown from or Godown To not accpeted blank", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If FrmItemAddon.CheckValidations() = False Then Exit Sub
    
    allocation.CheckBlankGrid
    If allocation.mblankgrid = True Then
        MsgBox "Dear User, Allocation not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If txtbatch.text <> "" Then
        If FindValue("Select IsNull(Code,'') From Stock where Branch='" + gBranch + "' and Code='" + cmbItemCode.text + "' And Batch='" + txtbatch.text + "'") <> cmbItemCode.text Then
            MsgBox "Entered batch not match this product code", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    If gHWSerial = "SPL079" Then
        If txtprodwonumber.text = "" Then
            MsgBox "Dear User, Blank work order no. not accepted", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    If gCompany = "PARIKH" Then
        If Trim(txtbatch.text) = "" Then
            MsgBox "Batch No. not entered", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    Dim mPName As String
    mPName = FindValue("Select isnull(Name,'') From Itemmaster Where Code = '" + cmbItemCode.text + "'")
    If mPName = "" Then
        MsgBox "Dear " + gUser + ", Entered code not found. Can't Accept", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mToGodown As String
    mToGodown = FindValue("Select IsNull(Code,'') from stores where Name='" + cmbToGodown.text + "' and Branch='" + gBranch + "'")
    If gCompany = "SURAJ" Then
        Dim mFindDoc As String
        mFindDoc = FindValue("Select IsNull(Type+Srl ,'') from Stock where Branch='" + gBranch + "' and  WoNumber='" + txtprodwonumber.text + "' and ProcessStage=" + CStr(Val(lblcycle.Caption)) + " and Store='" + mToGodown + "'")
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
    
    Dim mfromgodown As String
    Dim mSecondUnit As String
    mfromgodown = FindValue("Select code from stores where name='" + cmbGodown.text + "' and branch='" + gBranch + "'")
    'mToGodown = FindValue("Select code from stores where name='" + cmbgodownto.text + "' and branch='" + gBranch + "'")
    mToGodown = FindValue("Select code from stores where name='" + cmbToGodown.text + "' and branch='" + gBranch + "'")
    
    mSecondUnit = FindValue("Select secondunit from itemmaster where code='" + cmbItemCode.text + "'")
    
    If gCompany = "PARIKH" Or gCompany = "KNACK" Then
        If Val(FindValue("Select IsNull(sum(Qty),0) from Stock where Batch='" + txtbatch.text + "' and Store='" + mfromgodown + "' and Branch='" + gBranch + "' and NotinStock=0")) < Val(TxtQty.text) Then
            MsgBox gUser + ", Batch wise stock goes negative(-)", vbOKOnly + vbInformation
            Exit Sub
        End If
        
        If mSecondUnit <> "False" Then
            If Val(FindValue("Select IsNull(sum(Qty2),0) from Stock where Batch='" + txtbatch.text + "' and Store='" + mfromgodown + "' and Branch='" + gBranch + "' and NotinStock=0")) < Val(txtqty2.text) Then
                MsgBox gUser + ", Batch wise stock goes negative(-)", vbOKOnly + vbInformation
                Exit Sub
            End If
        End If
    End If
    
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
        rsStock!Code = cmbItemCode.text
        rsStock!Shift = Val(cmbshift.text)
        rsStock!QcRequire = FindValue("Select IsNull(QAReqd,0) from ItemMaster where Code='" + cmbItemCode.text + "'")
        mSendUnit = FindValue("select SecondUnit from Itemmaster where code='" + cmbItemCode.text + "'")
        
        rsStock!CurrName = "INR"
        rsStock!CurrRate = 1
        If i = 1 Then
            rsStock!sno = txtsno.text
            rsStock!Party = mToGodown
            rsStock!Store = IIf(mfromgodown <> "", mfromgodown, "000001")
            rsStock!Qty = Round(TxtQty.text * -1, 4)
            If mSendUnit = True Then
                rsStock!Qty2 = txtqty2.text * -1
            Else
                rsStock!Qty2 = 0
            End If
            rsStock!Amt = txtamt.text * -1
            rsStock!agreementnumber = "{"
        Else
            mSno = FindSno(txtsno.text)
            rsStock!Party = mfromgodown
            rsStock!sno = mSno
            rsStock!Store = IIf(mToGodown <> "", mToGodown, "000001")
            rsStock!Qty = Round(TxtQty.text, 4)
            If mSendUnit = True Then
                rsStock!Qty2 = txtqty2.text
            Else
                rsStock!Qty2 = 0
            End If
            rsStock!Pending = rsStock!Qty
            rsStock!Amt = txtamt.text
            rsStock!agreementnumber = "}"
        End If
        
        rsStock!Unit = FindValue("Select Unit from ItemMaster where Code='" + cmbItemCode.text + "'")
        If cmbunit2.Visible = True And cmbunit2.text <> "" Then rsStock!Unit2 = cmbunit2.text
        rsStock!PerUnit = lblunit.Caption
        rsStock!Rate = txtrate.text
        rsStock!UnitRate = Val(txtrate.text)
        rsStock!rateper = txtper.text
        rsStock!Narr = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
        rsStock!notinstock = 0
        rsStock!zQty = Trim(Str(Val(TxtQty.text)))
        rsStock!Batch = IIf(txtbatch.text <> "", txtbatch.text, "")
        rsStock!mfgdate = datemfg.mDocDate
        rsStock!ExpDate = dateexpiry.mDocDate
        rsStock!chlndate = DateDoc.mDocDate
        rsStock!Docdate = DateDoc.mDocDate
        ''.Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
        rsStock!Taxable = txtamt.text
        ''.Fields("unit2") = IIf(lblunit2.Visible = True, lblunit2.Caption, "")
        rsStock!Authorise = "A01"
        rsStock!AuthIds = gUser
        rsStock!prodate = DateDoc.mDocDate
        rsStock!HWSerial = gHWSerial
        rsStock!HWSerial2 = gHWSerial2
        rsStock!Cancelled = 0
        rsStock!FirstSNo = IIf(mRowSel = 1, 1, 0)
        rsStock!Wonumber = IIf(txtprodwonumber.text <> "", txtprodwonumber.text, "")
        rsStock!QcDone = 1
        rsStock!ProcessStage = Val(lblcycle.Caption)
        If gCompany <> "SURAJ" Then
            rsStock!IndNumber = txtIndent.text
        End If
        Call allocation.SaveData(rsStock)
        rsStock.Update
    Next
    rsStock.Close
    
    'If gCompany = "PARIKH" Then
    '    mSno = txtsno.text
    '    ParikhBarCodePrint
    'End If
    
    'Call prodaddon.TempSaveData("IM", "GT", mtype, mprefix, msrl, txtsno.text, cmbitemcode.text)
    'Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
    Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 inner join stores Stores1 on stores1.code=a.store and stores1.branch=a.branch and a.qty<0 order by sno", gridproduct)
    CnnDatabase.Execute "Delete From " + mTempStock + " Where Qty = 0 "
    
    lblQty.Caption = "TOTAL QTY" + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
    lblQty2.Caption = "TOTAL 2ND QTY" + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
    frameproduct.Visible = False
End Sub

Private Sub cmddiscard_Click()
    frameproduct.Visible = False
    Call lockcontroltagwise(frmgoodstrn, True, "")
    cmdprodadd.SetFocus
End Sub
Private Sub cmdexit_Click()
    Call tempfiledelete(mTempAlloc)
    Call tempfiledelete(mTempStock)
    DropTable mTempItemAddon
    DropTable mTempStock
    DropTable mTempAlloc
    'DeleteData mTempItemAddon, ""
    DropTable FrmItemAddon.mtempaddon
          
    Unload FrmItemAddon
    Unload frmmain
    Unload FrmAddon
    Unload frmgoodstrn
End Sub

Private Sub cmdprodadd_Click()
    lblcycle.Tag = ""
    Call lockcontroltagwise(frmgoodstrn, False, "")
    entrymodep = "Add"
    frameproduct.Top = (frmgoodstrn.Height - frameproduct.Height) / 2
    frameproduct.Left = (frmgoodstrn.Width - frameproduct.Width) / 2
    frameproduct.Visible = True
    Call txtboxtextblanktagwise(frmgoodstrn, "PROD")
    txtper.text = 1
    mSno = gridproduct.TextMatrix(gridproduct.Rows - 2, 1)
    txtsno.text = FindSno(mSno)
    If mDefGodown <> "" Then cmbGodown.text = mDefGodown
    'If cmbgodownto.ListCount > 0 Then cmbgodownto.ListIndex = 0
    If cmbissuedby.ListCount > 0 Then cmbissuedby.ListIndex = 0
    If cmbissuedto.ListCount > 0 Then cmbissuedto.ListIndex = 0
    
    If gCompany = "PARIKH" Then cmdbatch.Enabled = False
    Call txtper.GetData(1)
    
    If Val(txtsno.text) = 1 Then
        cmbItemCode.SetFocus
    End If
    
    Call FrmItemAddon.BlankGrid
    'If cmbgodown.Enabled = False Then cmdRejected.Visible = False
End Sub

Private Sub cmdSave_Click()
    Dim mproddetail As Currency
    mproddetail = FindValue("select count(*) from " + mTempStock)
    If mproddetail = 0 Then
        MsgBox "Dear " + gUser + ", No product detail entered", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If CheckPeriodLock(mtype, DateDoc.mDate) = True Then
        DateDoc.datesetfocus
        Exit Sub
    End If
    
    If mNegStock = "R" Then
        i = 0
        OpenRsView rsStock, mTempStock, " Qty<0"
        Dim mAllocStr As String
        Dim mSecondUnit As String
        With rsStock
            If .EOF = False Then
                .MoveFirst
                Do While .EOF = False
                    i = i + 1
                    If !Qty < 0 Then
                        mAllocStr = FetchAllocation(rsStock)
                        mSecondUnit = FindValue("Select SecondUnit from itemmaster where code='" + rsStock!Code + "'")
                        If GetNegStockItem(mNegStock, !Code) <> "" Then
                            If Abs(!Qty) > GetStock(!Code, "", !Store, mAllocStr) Then
                                MsgBox "Dear " + gUser + ", Stock Qty goes Negative(-) in Code " + !Code + "  Sno." + !sno, vbOKOnly + vbInformation
                                rsStock.Close
                                If mNegStock = "R" Then Exit Sub
                                
                            End If
                            If mSecondUnit <> "False" Then
                                If Abs(!Qty2) > GetStockQty2(!Code, "", !Store, mAllocStr) Then
                                    MsgBox "Dear " + gUser + ", Stock Qty2 goes Negative(-) in Code " + !Code + "  Sno." + !sno, vbOKOnly + vbInformation
                                    rsStock.Close
                                    If mNegStock = "R" Then Exit Sub
                                End If
                            End If
                        End If
                    End If
                    .MoveNext
                Loop
            End If
        End With
        rsStock.Close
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
    
    If UCase(EntryMode) = "ADD" Then
        mYearCode = gYearcode
        mprefix = getprefix("M", DateDoc.mDocDate)
        txtsrl.text = FindDocno("select isnull(max(srl),'') as srl from stock where Branch='" + gBranch + "' and  yearcode='" + mYearCode + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
        msrl = txtsrl.text
    End If
    
    SaveData
End Sub

Private Sub txtnarr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdAddon.SetFocus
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
    
    If UCase(gEntrymode) = "EDIT" Then
        CnnDatabase.Execute "delete from stock where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        CnnDatabase.Execute "delete from [addon@d] where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        CnnDatabase.Execute "delete from HPCRLabour where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        CnnDatabase.Execute "delete from addongt where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    End If
    
    'Stock Table Posting
    CnnDatabase.Execute "update " + mTempStock + " set WoNumber='" + TxtWoNumber.text + "'"
    CnnDatabase.Execute "Delete From " + mTempStock + " Where Qty = 0 "
    CnnDatabase.Execute "insert into stock select * from " + mTempStock
    
    'HPCRLabour
    Dim rslabour As New ADODB.Recordset
    rslabour.CursorLocation = adUseClient
    rslabour.Open "select * from HPCRLabour where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from " + mTempStock + " order by sno", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF <> True Then
    With rsStock
        rslabour.AddNew
        Call NullValueChange(rslabour)
        rslabour!Branch = .Fields("branch")
        rslabour!Shift = .Fields("shift")
        rslabour!EmpID = .Fields("empid")
        rslabour!Authorise = .Fields("authorise")
        rslabour!TouchValue = .Fields("touchvalue")
        rslabour!Docdate = .Fields("docdate")
        rslabour!Desgn = ""
        rslabour!Rate = .Fields("rate")
        rslabour!AuthIds = .Fields("authids")
        rslabour!Mould = ""
        rslabour!Code = .Fields("code")
        rslabour!Yearcode = .Fields("yearcode")
        rslabour!HWSerial = .Fields("hwserial")
        rslabour!srl = .Fields("srl")
        rslabour!Type = .Fields("type")
        rslabour!Prefix = .Fields("prefix")
        rslabour!SrlInStock = ""
        rslabour!Qty = .Fields("qty")
        rslabour!sno = .Fields("sno")
        rslabour!Store = .Fields("store")
        rslabour!HWSerial2 = .Fields("hwserial2")
        'rslabour!HoursWorked = .Fields("hoursworked")
        rslabour!MCSerial = .Fields("mcserial")
        rslabour!FirstSNo = .Fields("firstsno")
        rslabour!QtyEqsn = .Fields("QtyEqsn")
        rslabour!EnteredBy = .Fields("EnteredBy")
        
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
    
    End If
    rsStock.Close
    rslabour.Close
    
    'Addon Update
    Call addon.SaveData(gYearcode, "IV", "GT", mtype, mprefix, msrl, Trim(Str(mTouchValue)), DateDoc.mDocDate)
    'Call prodaddon.SaveData(gYearcode, "IV", "GT", mtype, mprefix, msrl, Trim(Str(mTouchValue)), DateDoc.mDocDate)
    FrmItemAddon.SaveData gYearcode, "IM", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    Me.MousePointer = vbDefault
    
    CnnDatabase.CommitTrans
    
    'Update Pending Indent Qty.
    'Changed on 14-03-2011
    'msqlstr = "Update IndentStk set Pending=Qty-" _
    '    & " IsNull((Select Sum(abs(Qty)) From Stock Where IndNumber=IndentStk.YearCode+IndentStk.Type+IndentStk.Prefix+IndentStk.Sno+IndentStk.Srl And Qty>0),0)" _
    '    & " Where YearCode+Type+Prefix+Sno+Srl in (Select IndNumber From " + mTempStock + " Where Qty>0 and Ltrim(Rtrim(IndNumber))<>'')"
    'CnnDatabase.Execute msqlstr
    OpenRsView rsStock, mTempStock, "Qty>0 and Ltrim(Rtrim(IndNumber))<>''", , "IndNumber"
    If rsStock.EOF = False Then
        rsStock.MoveFirst
        Do While rsStock.EOF = False
            msqlstr = "Update IndentStk set Pending=Qty-" _
                & " IsNull((Select Sum(abs(Qty)) From Stock Where Branch='" + gBranch + "' and  IndNumber=IndentStk.YearCode+IndentStk.Type+IndentStk.Prefix+IndentStk.Sno+IndentStk.Srl And Qty>0),0)" _
                & " Where YearCode='" + Left(rsStock!IndNumber, 11) + "' And Branch='" + gBranch + "' And Type='" + Mid(rsStock!IndNumber, 12, 3) + "' And Prefix='" + Mid(rsStock!IndNumber, 15, 8) + "' And Sno='" + Mid(rsStock!IndNumber, 23, 5) + "' And Srl='" + Mid(rsStock!IndNumber, 28) + "'"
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
    
    If EntryMode = "Edit" Then
        cmdexit_Click
    Else
        DeleteData mTempStock, ""
        DeleteData mTempAlloc, ""
        DeleteData mTempItemAddon, ""
        addon.deletedatafromtmp
        DeleteData FrmItemAddon.mtempaddon, ""
        gridproduct.Rows = 1
        gridproduct.Rows = 2
        gridproduct.FixedRows = 1
        'If gCompany = "SURAJ" Then
            gType = mtype: gPrefix = mprefix: gSrl = msrl
            cmdprint_Click
        'End If
    End If
End Function

Private Function defvartrtype()
    Dim rstrtype As New ADODB.Recordset
    With rstrtype
        OpenRsView rstrtype, "DocTypes", "Code='" + mtype + "' and Branch='" + gBranch + "'"
        If .EOF = False Then
            lblheading.Caption = !Name
            lblentrymode.Caption = EntryMode + " Mode"
            mDefGodown = FindValue("select name from stores where code='" + !DefaultStore + "' and Branch='" + gBranch + "'")
            mDefGodownTo = FindValue("select name from stores where code='" + !DefaultStoreTo + "' and Branch='" + gBranch + "'")
            mDefaultStore = !DefaultStore
            mDefaultStoreTo = !DefaultStoreTo
            lblheading.Caption = !Name + " - " + !Code
            If mDefGodown <> "" Then
                cmbGodown.text = mDefGodown
                cmbGodown.Enabled = False
                If Right(mtype, 2) = "T7" Then cmbGodown.Enabled = True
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

Private Sub Label33_Click()

End Sub



Private Sub lblTo_Click()
    'cmbgodownto.Enabled = True
    'If lblCycle.Tag <> "S" Then lblCycle.Caption = Val(lblCycle.Caption) + 1
    'lblCycle.Tag = "S"
End Sub

Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
End Sub

Private Sub PrintDoc_PrintDoc()
    pointerglass
    Call PrintVoucher(gYearcode, gType, gPrefix, gSrl, printdoc.mdesignname)
    printdoc.Visible = False
    pointerdefault
End Sub
Private Sub txtBatchSel_Click()

    If TxtWoNumber.text = "" Then
        MsgBox "Workorder no. not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If gCompany = "PARIKH" Or gCompany = "KNACK" Then
        If cmbToGodown.ListIndex = -1 Then
            MsgBox "StoreTo not selected", vbOKOnly + vbInformation
            Exit Sub
        End If
        mDefaultStoreTo = FindValue("Select code from stores where name='" + cmbToGodown.text + "' and Branch='" + gBranch + "'")
    End If
    
    If mDefaultStore = "" Or mDefaultStoreTo = "" Then
        MsgBox "Default From & To godown not selected in transaction type", vbOKOnly + vbInformation
        Exit Sub
    End If

    Dim mIndentItem As String, mFinishItem As String
    Dim mAllocStr As String
    Dim mAllocField As String
    Dim agtype As String
    mFinishItem = FindValue("Select IsNull(code,'') from workorder where Branch='" + gBranch + "' and YearCode+Type+Prefix+Srl='" + TxtWoNumber.text + "' and SubType in ('MP','GT','IC','RP') and Qty>0")
    OpenRsView rsStock, "WorkOrder", "YearCode+Type+Prefix+Srl='" + TxtWoNumber.text + "' and Branch='" + gBranch + "'"
    For i = 0 To rsStock.Fields.Count - 1
        If Left(UCase(rsStock.Fields(i).Name), 1) = "X" Then mAllocField = mAllocField + rsStock.Fields(i).Name + ","
    Next
    rsStock.Close
    
    mFinishItem = ""
    
    If InStr(UCase(lblheading.Caption), "SLITTING") <> 0 And gCompany = "PARIKH" Then
        OpenRsView rsStock, "Stock", "Branch='" + gBranch + "' and WONumber='" + TxtWoNumber.text + "' And Qty>0 And Type in ('MSG','MSN') ", , "Distinct Code"
    Else
        OpenRsView rsStock, "Stock", "Branch='" + gBranch + "' and WONumber='" + TxtWoNumber.text + "' And Qty>0 and notinstock = 0", , "Distinct Code"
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
    
    'If mFinishItem + mIndentItem = "" Then
    '    MsgBox "Dear User, Workorder no. or Indent no. not select proper", vbOKOnly + vbInformation
    '    Exit Sub
    'End If
    
    Dim mQty As Currency, mQty1 As Currency, rsBatchNew As New ADODB.Recordset
    If mAllocField <> "" Then mAllocField = Mid(mAllocField, 1, Len(mAllocField) - 1)
    mIndentItem = FindValue("Select Code from IndentStk where Branch='" + gBranch + "' and YearCode+TYpe+Prefix+Sno+Srl='" + txtIndent.text + "'")
    With frmpickdata
        .Tag = "Batch"
        .mMultiSelect = True
        '01042008WRK        000123
        If InStr("100011 100046", mDefaultStore) <> 0 And gCompany = "PARIKH" Then
            '100011,100046  Slitting store
            '.mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where SubTYpe='MP' And Store='" + mDefaultStore + "' And SubType='MP' And NotinStock=0 And Left(WONumber,19)='" + Left(txtwonumber.text, 19) + "' And Right(WONumber,6)='" + Right(txtwonumber.text, 6) + "'  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " Group By Batch,ExpDate,MfgDate,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
            .mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Branch='" + gBranch + "' and Store='" + mDefaultStore + "' And NotinStock=0 And Left(WONumber,19)='" + Left(TxtWoNumber.text, 19) + "' And Right(WONumber,6)='" + Right(TxtWoNumber.text, 6) + "'  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") _
                & " And Batch in (Select distinct Batch from Stock S where Branch='" + gBranch + "' and Store='" + mDefaultStore + "' And NotinStock=0 And SubType='MP' and Qty>0 And Left(WONumber,19)='" + Left(TxtWoNumber.text, 19) + "' And Right(WONumber,6)='" + Right(TxtWoNumber.text, 6) + "')" _
                & " Group By Branch,Batch,ExpDate,MfgDate,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
        Else
            'Changed On 26/08/2011 For Parikh Pick below list on basis of selected workorder
            '.mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Store='" + mDefaultStore + "' And NotinStock=0  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " Group By Batch,ExpDate,MfgDate,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
            .mRepStr = "Select Batch,Sum(Qty) as Qty,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Branch='" + gBranch + "' and Store='" + mDefaultStore + "' And NotinStock=0  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " And WONumber='" + TxtWoNumber.text + "' Group By Branch,Batch,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
            '.mRepStr = "Select Batch,Sum(Qty) as Qty,MFGDate,Expdate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Store='" + mDefaultStore + "' And NotinStock=0  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " And WONumber='" + txtWoNumber.text + "' Group By Batch,Code,Mfgdate,Expdate Having(Sum(Qty))>0 Order by [Product Name],Batch"
        End If
        
        .Show vbModal
        If .Tag <> "" Then
            ''DeleteData mTempStock, ""
            Dim rsBatch As New ADODB.Recordset
            Dim mSno As String, Y As Integer
            DeleteData mTempStock, ""
            OpenRsAdd rsStock, mTempStock, ""
            OpenRsView rsBatch, "", "", "Select distinct Code,Batch," + mAllocField + " From Stock where Branch='" + gBranch + "' and Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + TxtWoNumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'"
            If rsBatch.EOF = False Then
                rsBatch.MoveFirst
                Do While rsBatch.EOF = False
                
                    For i = 1 To 2
                        rsBatchNew.CursorLocation = adUseClient
                        rsBatchNew.Open "Select IsNull(sum(Qty),0) as Qty,IsNull(sum(Qty2),0) as Qty2 from Stock where Branch='" + gBranch + "' and Batch='" + rsBatch!Batch + "' And Code='" + rsBatch!Code + "' and  Store='" + mDefaultStore + "' And NotinStock=0", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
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
                        wt = FindValue("Select Top 1 Isnull(Wt,0) From Stock where Branch='" + gBranch + "' and Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + TxtWoNumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        rsStock!wt = Val(wt)
                        
                        
                        
                        rsStock!QcRequire = FindValue("Select IsNull(QAReqd,0) from ItemMaster where Code='" + rsBatch!Code + "'")
                        mSendUnit = FindValue("Select SecondUnit from itemmaster where code='" + rsBatch!Code + "'")
                        
                        rsStock!CurrName = "INR"
                        rsStock!CurrRate = 1
                        If i = 1 Then
                            rsStock!Party = mDefaultStoreTo
                            rsStock!Store = mDefaultStore
                            rsStock!Qty = mQty * -1
                            If mSendUnit = True Then
                                rsStock!Qty2 = mQty1 * -1
                            Else
                                rsStock!Qty2 = 0
                            End If
                            rsStock!agreementnumber = "{"
                        Else
                            rsStock!Party = mDefaultStore
                            rsStock!Store = mDefaultStoreTo
                            rsStock!Qty = mQty
                            If mSendUnit = True Then
                                rsStock!Qty2 = mQty1
                            Else
                                rsStock!Qty2 = 0
                            End If
                            rsStock!agreementnumber = "}"
                        End If
                        
                        
                        rsStock!Unit = FindValue("Select Unit from ItemMaster where Code='" + rsBatch!Code + "'")
                        'rsStock!PerUnit = rsBatch!Unit
                        rsStock!PerUnit = FindValue("Select Top 1 Isnull(Unit,'') From Stock where Branch='" + gBranch + "' and Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + TxtWoNumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        'rsStock!Unit2 = rsBatch!Unit2
                        rsStock!Unit2 = FindValue("Select Top 1 Isnull(Unit2,'') From Stock where Branch='" + gBranch + "' and Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + TxtWoNumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        Dim Rate As String
                        Rate = FindValue("Select Top 1 Isnull(Rate,0) From Stock where Branch='" + gBranch + "' and Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + TxtWoNumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        rsStock!Rate = Val(Rate)
                        rsStock!Amt = Round(mQty * rsStock!Rate, 2)
                        rsStock!UnitRate = rsStock!Rate
                        rsStock!rateper = txtper.text
                        
                        rsStock!zQty = Trim(Str(mQty))
                        rsStock!Batch = rsBatch!Batch
                        Dim mfgdate As String, ExpDate As String
                        mfgdate = FindValue("Select Top 1 MfgDate From Stock where Branch='" + gBranch + "' and  Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + TxtWoNumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        ExpDate = FindValue("Select Top 1 ExpDate From Stock where Branch='" + gBranch + "' and  Store='" + mDefaultStore + "' and Batch in (" + .Tag + ") and Qty>0 and WONumber='" + TxtWoNumber.text + "' And NotInStock=0 And Left(Authorise,1)='A'")
                        rsStock!mfgdate = mfgdate
                        rsStock!ExpDate = ExpDate
                        rsStock!chlndate = DateDoc.mDocDate
                        ''.Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
                        rsStock!Taxable = rsStock!Amt
                        rsStock!Pending = 0
                        
'------------'Added By Ritesh on 11-Jul-2011
                         
                        agtype = FindValue("Select AuthReq from Doctypes where Branch='" + gBranch + "' and  code = '" + mtype + "' ")
                                               
                        If agtype = True Then
                           rsStock!Authorise = "N00"
                           rsStock!QcDone = 0
                           rsStock!notinstock = 1
                        Else
                           rsStock!Authorise = "A01"
                           rsStock!QcDone = 1
                           rsStock!notinstock = 0
                        End If
                        
                        rsStock!AuthIds = gUser
                        rsStock!prodate = DateDoc.mDocDate
                        rsStock!HWSerial = gHWSerial
                        rsStock!HWSerial2 = gHWSerial2
                        rsStock!Cancelled = 0
                        rsStock!Wonumber = TxtWoNumber.text
                        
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
 
    'Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
    Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 inner join stores Stores1 on stores1.code=a.store and stores1.branch=a.branch and a.qty<0 order by sno", gridproduct)
    'Added on 13-Mar-2012 by Ritesh
    lblQty.Caption = "TOTAL QTY" + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
    lblQty2.Caption = "TOTAL 2ND QTY" + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
    'Added on 07-Jan-2012 by Ritesh
    gridproduct.TopRow = gridproduct.Rows - 1
End Sub

Private Sub txtIndent_DblClick()
    If TxtWoNumber.text = "" Then Exit Sub
    With frmpickdata
        If gCompany <> "SURAJ" Then
            .mMultiSelect = False
            .mRepStr = " from IndentStk" _
                & " Inner Join ItemMaster on ItemMaster.Code=IndentStk.Code " _
                & " Where IndentStk.Pending>0 And IndentStk.SubType='MR' And Left(WoNumber,22)='" + Left(TxtWoNumber.text, 22) + "' And Right(WoNumber,6)='" + Right(TxtWoNumber.text, 6) + "'"
            .mRepCode = "PICKDATA - Indent"
            .lblheading.Caption = "Pick From Material Requisition"
            .Tag = "Indent"
            .Show vbModal
            txtIndent.text = .Tag
        End If
    End With
    Unload frmpickdata
End Sub

Private Sub txtprodnarr_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           KeyAscii = 0
           cmdaccept.SetFocus
        End If
End Sub

Private Sub txtprodwonumber_DblClick()
    If gCompany <> "SURAJ" Then Exit Sub
    lblcycle.Caption = ""
    With frmpickdata
        .mMultiSelect = False
        .mRepStr = " from workorder as a"
        .mRepStr = frmpickdata.mRepStr + " inner join itemmaster on itemmaster.code=a.code"
        If gCompany = "SURAJ" Then
            If InStr(UCase(lblheading.Caption), "STD") <> 0 Then
                .mRepStr = .mRepStr + " Where a.Type like '%WSL%'"
            ElseIf InStr(UCase(lblheading.Caption), "SPD") <> 0 Then
                .mRepStr = .mRepStr + " Where a.Type like '%WDL%'"
            ElseIf InStr(UCase(lblheading.Caption), "MPD") <> 0 Then
                .mRepStr = .mRepStr + " Where a.Type like '%WML%'"
            ElseIf InStr(UCase(lblheading.Caption), "WPD") <> 0 Then
                .mRepStr = .mRepStr + " Where a.Type like '%WPL%'"
            End If
        End If
        .mRepStr = frmpickdata.mRepStr + " order by a.docdate,a.type,a.srl"
        .mRepCode = "PICKDATA - WORKORDER"
        .mFormOpen = frmgoodstrn.Name
        .lblheading.Caption = "Pick from Work Order"
        .Tag = "WorkOrder"
        .Show vbModal
        If .Tag <> "" Then
            txtprodwonumber.text = .Tag
            PickWorkOrder
        End If
    End With
    Unload frmpickdata
    If mLockProcess = True And Val(lblcycle.Caption) <> 0 Then
        lblcycle.Caption = Val(lblcycle.Caption) + 1
    End If
End Sub

Private Sub txtprodwonumber_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtqty_LostFocus()
    Call allocation.UnitConvertion(cmbItemCode.text, mtype, mprefix, msrl, txtsno.text, TxtQty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, True)
    Call txtamt.GetData(txtrate.text * (TxtQty.text / IIf(Val(txtper.text) <> 0, Val(txtper.text), 1)))
End Sub

Private Sub txtQty_nextsetfocus()
    txtrate.SetFocus
End Sub

Public Function PickWorkOrder()
    allocation.GridEnable True
    mWONo = txtprodwonumber.text
    mGodown = FindValue("Select IsNull(Code,'') from Stores where name='" + cmbGodown.text + "' and Branch='" + gBranch + "'")
    Dim mFindDoc As String
    'mfinddoc = FindValue("select yearcode+'  '+type+srl from stock where subtype='GT' and wonumber='" + txtprodwonumber.text + "' and type='" + mType + "'")
    If mFindDoc <> "" Then
        MsgBox "Dear " + gUser + ", Material already transfer against this work order in doc.no." + mFindDoc, vbOKOnly + vbInfoBackground
        txtprodwonumber.text = ""
        Exit Function
    End If
    
    Dim mPassCycle As String
    'mPassCycle = FindValue("select IsNull(F023,'') from AddonWo where yearcode+type+prefix+srl='" + txtprodwonumber.text + "'")
    txtbatch.text = FindValue("select IsNull(F020,'') from AddonWo where Branch='" + gBranch + "' and  yearcode+type+prefix+srl='" + txtprodwonumber.text + "'")
    
    Dim rsworkorder As New ADODB.Recordset
    rsworkorder.CursorLocation = adUseClient
    rsworkorder.Open "Select * from Stock where Branch='" + gBranch + "' and  SubType='MP' and Qty>0 and Store='" + mGodown + "' and Wonumber='" + txtprodwonumber.text + "' order by ProcessStage desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsworkorder.RecordCount < 1 Then
        rsworkorder.Close
        rsworkorder.Open "Select * from Stock where Branch='" + gBranch + "' and  SubType='GT' and Qty>0 and Store='" + mGodown + "' and Wonumber='" + txtprodwonumber.text + "' order by ProcessStage desc,touchvalue desc", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsworkorder.RecordCount < 1 Then
            rsworkorder.Close
            If mPassCycle = "Y" Then
                rsworkorder.Open "select * from workorder where Branch='" + gBranch + "' and yearcode+type+prefix+srl='" + txtprodwonumber.text + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            Else
                rsworkorder.Open "select * from workorderStk where Branch='" + gBranch + "' and yearcode+type+prefix+srl='" + txtprodwonumber.text + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            End If
        End If
    End If
    If rsworkorder.EOF = False Then
        cmbItemCode.text = rsworkorder.Fields("code")
        'rsItemCode.MoveFirst
        'rsItemCode.Find ("code='" + rsworkorder.Fields("code") + "'")
        'If rsItemCode.EOF = False Then
        '    cmbitemname.text = rsItemCode.Fields("name")
        '    lblunit.Caption = rsItemCode.Fields("unit")
        'End If
        cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + rsworkorder!Code + "'")
        lblunit.Caption = FindValue("Select IsNull(Unit,'') from ItemMaster where Code='" + rsworkorder!Code + "'")
        
        'Call cmbitemcode_LostFocus
        Call CheckUnit2(cmbItemCode.text)
        Call allocation.GetData(rsworkorder.Fields("code"))
        Call allocation.PickDataFromTable(rsworkorder)
        Call TxtQty.GetData(rsworkorder.Fields("qty"))
        Call txtqty2.GetData(rsworkorder.Fields("qty2"))
        If gCompany = "SURAJ" Then
            For i = 0 To cmbunit2.ListCount - 1
                cmbunit2.ListIndex = i
                If cmbunit2.text = "Pcs" Then
                    Exit For
                End If
            Next
            'lblCycle.Caption = FindValue("select F022 from AddonWo where yearcode+type+prefix+srl='" + txtprodwonumber.text + "'")
            mGodown = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbGodown.text + "' and Branch='" + gBranch + "'")
            CnnDatabase.Execute "Select getdate()"
            lblcycle.Caption = FindValue("select IsNUll(Max(ProcessStage),0) from Stock where WoNumber='" + txtprodwonumber.text + "' and Store='" + mGodown + "'")
            If Val(lblcycle.Caption) = 0 Then lblcycle.Caption = "1"
            If mtype = "GTX" Or mtype = "GPX" Then lblcycle.Caption = Val(lblcycle.Caption) + 1
        End If
            
        allocation.GridEnable False
    End If
    rsworkorder.Close
End Function

Private Sub txtqty2_LostFocus()
    If TxtQty.text = 0 Then Call allocation.UnitConvertion(cmbItemCode.text, mtype, mprefix, msrl, txtsno.text, TxtQty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, False)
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
    mStore = FindValue("Select IsNull(Code,'') From Stores where Name='" + cmbToGodown.text + "' and Branch='" + gBranch + "'")
    If mStore = "" Then
        MsgBox "To Store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If frmgoodstrn.txtquickprod.text <> "" Then
        mBatch = Mid(txtquickprod.text, 2, Len(txtquickprod.text) - 1)
        If FindValue("Select IsNull(Batch,'') from " + mTempStock + " where Batch='" + mBatch + "'") = mBatch Then
            MsgBox "This Batch is already selected", vbOKOnly + vbInformation
            Exit Sub
        End If
        mDefaultStoreTo = FindValue("Select code from stores where name='" + cmbToGodown.text + "' and Branch='" + gBranch + "'")
        mSno = FindValue("Select max(IsNull(Sno,'')) From " + mTempStock)
        Dim mBatchQty As Currency, mBatchQty2 As Currency, rsStk As New ADODB.Recordset
        mBatchQty = Val(FindValue("select IsNull(sum(qty),0) as qty from stock where Branch='" + gBranch + "' and store='" + mDefaultStore + "' and batch='" + mBatch + "' and NotinStock=0 "))
        mBatchQty2 = Val(FindValue("select IsNull(sum(qty2),0) as qty from stock where Branch='" + gBranch + "' and store='" + mDefaultStore + "' and batch='" + mBatch + "' and NotinStock=0 "))
        Dim mLink As String
        'mLink = FindValue("Select Top 1 IsNull(Yearcode+Type+Prefix+Sno+Srl,'') as mLink from stock where Branch='" + gBranch + "' and store = '" + mDefaultStore + "' and batch='" + mBatch + "' and NotinStock=0 Order By Touchvalue Desc")
        
        'CnnDatabase.Execute "insert into " + mTempItemAddon + " Select * from Addon@D where Branch='" + gBranch + "' and yearcode+Type+Prefix+Sno+srl = '" + mLink + "'"

        If mBatchQty > 0 Then
            OpenRsAdd rsStock, mTempStock, ""
            OpenRsView rsStk, "Stock", "batch='" + mBatch + "' And Store='" + mDefaultStore + "' And Branch='" + gBranch + "' and NotInStock=0 And Qty>0 order by touchvalue desc"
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
                        !Docdate = DateDoc.mDocDate
                        !Shift = Val(cmbshift.text)
                        !QcRequire = FindValue("Select IsNull(QAReqd,0) from ItemMaster where Code='" + rsStk!Code + "'")
                        !Unit = FindValue("Select Unit from ItemMaster where Code='" + rsStk!Code + "'")
                        mSendUnit = ""
                        mSendUnit = FindValue("Select SecondUnit from ItemMaster where Code='" + rsStk!Code + "'")
                        If i = 1 Then
                            !sno = mSno
                            !Party = mDefaultStoreTo
                            !Store = mDefaultStore
                            !Qty = mBatchQty * -1
                            If mSendUnit = True Then
                                !Qty2 = mBatchQty2 * -1
                            Else
                                !Qty2 = 0
                            End If
                            !agreementnumber = "{"
                        Else
                            !Party = mDefaultStore
                            !sno = mSno
                            !Store = mDefaultStoreTo
                            !Qty = mBatchQty
                            If mSendUnit = True Then
                                !Qty2 = mBatchQty2
                            Else
                                !Qty2 = 0
                            End If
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
                           !Authorise = "N00"
                           !QcDone = 0
                           !notinstock = 1
                        Else
                           !Authorise = "A01"
                           !QcDone = 1
                           !notinstock = 0
                        End If
                        !AuthIds = gUser
                        !Wonumber = TxtWoNumber.text
                        .Update
                    Next
                End If
            End With
            rsStock.Close
            rsStk.Close
        Else
            MsgBox "Dear " + gUser + "," + Chr(13) + "Batch Not Found", vbOKOnly + vbInformation
        End If
        Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 inner join stores Stores1 on stores1.code=a.store and stores1.branch=a.branch and a.qty<0 order by sno", gridproduct)
        'Added on 07-Jan-2012 by Ritesh
        gridproduct.TopRow = gridproduct.Rows - 1
        cmbItemCode.Locked = True
        txtquickprod.text = ""
        lblQty.Caption = "TOTAL QTY" + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
    lblQty2.Caption = "TOTAL 2ND QTY" + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
    End If
    txtquickprod.text = ""
    txtquickprod.SetFocus
    'cmbToGodown.Enabled = False
End Sub

Private Sub txtquickprod_Validate(Cancel As Boolean)
    If txtquickprod.text = "" Or Mid(txtquickprod.text, 1, 1) <> ":" Then Exit Sub
    
    If mDefaultStore = "" Then
        MsgBox "Default store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mStore As String
    mStore = FindValue("Select IsNull(Code,'') From Stores where Name='" + cmbToGodown.text + "' and Branch='" + gBranch + "'")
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
        mBatchQty = Val(FindValue("select IsNull(sum(qty),0) as qty from stock where Branch='" + gBranch + "' and store='" + mDefaultStore + "' and batch='" + mBatch + "' and NotinStock=0 "))
        mBatchQty2 = Val(FindValue("select IsNull(sum(qty2),0) as qty from stock where Branch='" + gBranch + "' and store='" + mDefaultStore + "' and batch='" + mBatch + "' and NotinStock=0 "))
        
        Dim mLink As String
        mLink = FindValue("Select Top 1 IsNull(Yearcode+Type+Prefix+Sno+Srl,'') as mLink from stock where Branch='" + gBranch + "' and store = '" + mDefaultStore + "' and batch='" + mBatch + "' and NotinStock=0 Order By Touchvalue Desc")
        
        CnnDatabase.Execute "insert into " + mTempItemAddon + " Select * from Addon@D where Branch='" + gBranch + "' and  yearcode+Type+Prefix+Sno+srl = '" + mLink + "'"

        
        If mBatchQty > 0 Then
            OpenRsAdd rsStock, mTempStock, ""
            OpenRsView rsStk, "Stock", "Branch='" + gBranch + "' and batch='" + mBatch + "' And Store='" + mDefaultStore + "' And NotInStock=0 And Qty>0 order by touchvalue desc"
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
                        !QcRequire = FindValue("Select IsNull(QAReqd,0) from ItemMaster where Code='" + rsStk!Code + "'")
                        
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
                           !Authorise = "N00"
                           !QcDone = 0
                           !notinstock = 1
                        Else
                           !Authorise = "A01"
                           !QcDone = 1
                           !notinstock = 0
                        End If
                        !Docdate = DateDoc.mDocDate
                        !AuthIds = gUser
                        !Wonumber = TxtWoNumber.text
                        
                        .Update
                    Next
                End If
            End With
            rsStock.Close
            rsStk.Close
        Else
            MsgBox "Dear " + gUser + "," + Chr(13) + "Batch Not Found", vbOKOnly + vbInformation
        End If
        'Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 inner join stores Stores1 on stores.code=a.Party and stores.branch=a.branch and a.qty<0 order by sno", gridproduct)
        Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 inner join stores Stores1 on stores1.code=a.store and stores1.branch=a.branch and a.qty<0 order by sno", gridproduct)
        lblQty.Caption = "TOTAL QTY" + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
        lblQty2.Caption = "TOTAL 2ND QTY" + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
        gridproduct.TopRow = gridproduct.Rows - 1
        FrmItemAddon.SetData
    End If
    txtquickprod.text = ""
    txtquickprod.SetFocus
End Sub

Private Sub txtrate_LostFocus()
    Call txtamt.GetData(txtrate.text * (TxtQty.text / IIf(Val(txtper.text) = 0, 1, (txtper.text))))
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
    Dim viewstore As String
    If rsStock.EOF = False Then
        Call DateDoc.getdate(rsStock!Docdate)
        txtsrl.text = msrl
        ComboDataSelect cmbToGodown, FindValue("Select Name from Stores Where Code = '" + rsStock!Party + "' ANd Branch='" + gBranch + "' ")
    End If
    
    rsStock.Close
    'cmbshift.text = rsStock!Shift
    CnnDatabase.Execute "insert into " + mTempStock + " select * from stock where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    'ADDED BY RITESH ON 02-JAN-2012
    CnnDatabase.Execute "insert into " + mTempItemAddon + " Select * from Addon@D where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    
    
    lblQty.Caption = lblQty.Caption + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
    lblQty2.Caption = lblQty2.Caption + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
    
    Call griddataentrysetting("DataEntry - Goods Transfer", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch=a.branch and a.qty<0 inner join stores Stores1 on stores1.code=a.store and stores1.branch=a.branch and a.qty<0 order by sno", gridproduct)
    'FrmItemAddon.mtempaddon = mTempItemAddon
    If UCase(EntryMode) = "DELETE" Then
        cmdprodadd.Enabled = False
        cmdproddelete.Enabled = False
        cmdprodchange.Enabled = False
        gridproduct.Enabled = False
        cmdSave.Visible = False
        cmdDelete.Visible = True
    End If
    If UCase(EntryMode) = "PRINT" Then
        gUser = gUser
        cmdprodadd.Enabled = False
        cmdproddelete.Enabled = False
        cmdprodchange.Enabled = False
        'gridproduct.Enabled = False
        cmdSave.Enabled = False
    End If
    FrmAddon.GetDataEdit
End Function

Private Sub txtwonumber_Click()
    '***** for pick process add by pankaj on 28-7-12 *****
        Dim DProcess As String
        DProcess = FindValue("select DefProcess from Doctypes where Branch='" + gBranch + "' and Subtype='GT' and Code='" + mtype + "'")
    
    With frmpickdata
        If gCompany <> "SURAJ" Then
            .mMultiSelect = False
           ' .mRepStr = " from workorder as a" & _
           '     " inner join itemmaster on itemmaster.code=a.code" & _
           '     " Where a.CloseFlag=0" & _
           '     " order by a.docdate,a.type,a.srl"
              .mRepStr = " from Workorder as a " & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " inner join WorkorderProcess " & _
                    " on a.Branch = WorkorderProcess.Branch And " & _
                    " a.YearCode = WorkorderProcess.YearCode and " & _
                    " a.Type = WorkorderProcess.Type and " & _
                    " a.Prefix = WorkorderProcess.Prefix and " & _
                    " a.srl = WorkorderProcess.srl " & _
                    " And WorkorderProcess.Process = '" + DProcess + "' Where Isnull(WorkorderProcess.Completed,0) = 0 " & _
                    " and a.Closeflag = 0 And a.Branch = '" + gBranch + "'"
            .mRepCode = "PICKDATA - WORKORDER"
            .lblheading.Caption = "Pick from Work Order"
            .Tag = "WorkOrder"
            .Show vbModal
            TxtWoNumber.text = .Tag
            .mRepCode = ""
        End If
    End With
    Unload frmpickdata
    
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

Private Function PrintVoucher(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xdesignname As String)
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
        msqlstr = msqlstr + " left outer join addonGT on  AddonGT.Branch = '" + gBranch + "' And addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " where Stock.Branch = '" + gBranch + "' And stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "'"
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
        msqlstr = msqlstr + " left outer join addonGT on  AddonGT.Branch = '" + gBranch + "' And addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        'msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "'  order by stock.sno"
        'Added on 23-Dec-2011 By Ritesh
        msqlstr = msqlstr + " where  Stock.Branch = '" + gBranch + "' And stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "'  " + IIf(gSubtype = "GT", " And Stock.Qty>0 ", "") + " order by stock.sno"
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
        rsData.Open "select * from stock where  Stock.Branch = '" + gBranch + "' And yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' And Qty<0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    'Added on 23-Dec-2011 By Ritesh
    ElseIf gSubtype = "GT" And InStr(xdesignname, "BARCODE") = 0 Then
        rsData.Open "select * from stock where  Stock.Branch = '" + gBranch + "' And yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' And Qty>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "select * from stock where  Stock.Branch = '" + gBranch + "' And yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
            msqlstr = " from stock"
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
            msqlstr = msqlstr + " left outer join [addon@d] on Stock.Branch = Addon@D.BRanch And [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
            msqlstr = msqlstr + " where   Stock.Branch = '" + gBranch + "' And  stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "' order by stock.sno"
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                mtop = 0
                
                PageBreak xYearCode, xtype, xPrefix, xsrl, xdesignname
                
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from stock"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
                msqlstr = msqlstr + " left outer join [addon@d] on Stock.Branch = Addon@D.Branch And [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
                msqlstr = msqlstr + " where   Stock.Branch = '" + gBranch + "' And  stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "' order by stock.sno"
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
        msqlstr = msqlstr + " left outer join addonGT on AddonGT.Branch = '" + gBranch + "' And addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " where  Stock.Branch = '" + gBranch + "' And  stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

Private Sub PageBreak(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xdesignname As String)
    Dim rsDocDesign As New ADODB.Recordset
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonGT on addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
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
        msqlstr = msqlstr + " where stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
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
        msqlstr = msqlstr + " where stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Sub

