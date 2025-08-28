VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmSubCont 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9480
   ClientLeft      =   15
   ClientTop       =   120
   ClientWidth     =   13440
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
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
   ScaleHeight     =   9480
   ScaleWidth      =   13440
   Begin SSLProd.printdoc printdoc 
      Height          =   3735
      Left            =   2520
      TabIndex        =   102
      Top             =   3360
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   6588
   End
   Begin VB.ComboBox cmbMachine 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   0
      TabIndex        =   79
      Text            =   "Combo1"
      Top             =   1920
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Frame frameproduct 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8055
      Left            =   1680
      TabIndex        =   41
      Top             =   600
      Visible         =   0   'False
      Width           =   10335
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
         TabIndex        =   103
         Tag             =   "PROD"
         Top             =   6840
         Width           =   3855
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   1800
         TabIndex        =   93
         Top             =   3000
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
            TabIndex        =   95
            Tag             =   "PROD"
            Top             =   0
            Width           =   1935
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
            Left            =   2040
            TabIndex        =   94
            Tag             =   "PROD"
            Top             =   120
            Width           =   255
         End
         Begin SSLProd.datecontrol dateexpiry 
            Height          =   315
            Left            =   6600
            TabIndex        =   96
            Top             =   0
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
         End
         Begin SSLProd.datecontrol datemfg 
            Height          =   315
            Left            =   3600
            TabIndex        =   97
            Tag             =   "PROD"
            Top             =   0
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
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
            Left            =   2520
            TabIndex        =   99
            Top             =   0
            Width           =   1335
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
            Left            =   5400
            TabIndex        =   98
            Top             =   0
            Width           =   1575
         End
      End
      Begin VB.OptionButton optmfg 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Mfg."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   325
         Left            =   1800
         Style           =   1  'Graphical
         TabIndex        =   78
         TabStop         =   0   'False
         Tag             =   "PROD"
         Top             =   2400
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optconsume 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Consume"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   325
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   77
         TabStop         =   0   'False
         Tag             =   "PROD"
         Top             =   2400
         Width           =   1095
      End
      Begin VB.ComboBox cmbGodown 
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
         TabIndex        =   3
         Text            =   "CMBGodown"
         Top             =   1920
         Width           =   3375
      End
      Begin VB.TextBox txtIssueNo 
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
         TabIndex        =   7
         Tag             =   "PROD"
         Top             =   4680
         Visible         =   0   'False
         Width           =   3855
      End
      Begin VB.TextBox txtProdOrd 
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
         Left            =   6120
         TabIndex        =   8
         Tag             =   "PROD"
         Top             =   5760
         Width           =   3855
      End
      Begin VB.ComboBox cmbprodmachine 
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
         TabIndex        =   50
         Tag             =   "PROD"
         Top             =   5760
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.ComboBox cmblabour 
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
         TabIndex        =   49
         Tag             =   "PROD"
         Top             =   5280
         Visible         =   0   'False
         Width           =   3855
      End
      Begin VB.ComboBox cmbreason 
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
         TabIndex        =   48
         Tag             =   "PROD"
         Top             =   5280
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.ComboBox cmbprodprocess 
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
         Left            =   6960
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   47
         Tag             =   "PROD"
         Top             =   4680
         Visible         =   0   'False
         Width           =   2895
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
         Left            =   6240
         TabIndex        =   46
         Tag             =   "PROD"
         Top             =   3600
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdProdAddon 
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
         TabIndex        =   10
         Tag             =   "PROD"
         Top             =   7440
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
         Locked          =   -1  'True
         TabIndex        =   45
         Tag             =   "PROD"
         Top             =   240
         Width           =   735
      End
      Begin VB.ComboBox cmbItemCode 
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
         TabIndex        =   1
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
         TabIndex        =   44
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
         Height          =   495
         Left            =   1800
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   9
         Tag             =   "PROD"
         Top             =   6240
         Width           =   6735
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
         Left            =   5520
         Style           =   1  'Graphical
         TabIndex        =   43
         Tag             =   "Weight"
         Top             =   1920
         Width           =   1695
      End
      Begin VB.TextBox txtSolidPercentage 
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
         Left            =   8640
         Locked          =   -1  'True
         TabIndex        =   42
         Tag             =   "PROD"
         Top             =   4680
         Visible         =   0   'False
         Width           =   735
      End
      Begin SSLProd.allocation allocation 
         Height          =   1815
         Left            =   7440
         TabIndex        =   2
         Top             =   600
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   3201
      End
      Begin SSLProd.numtxt txtamt 
         Height          =   375
         Left            =   8640
         TabIndex        =   51
         Tag             =   "PROD"
         Top             =   4080
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtper 
         Height          =   375
         Left            =   4680
         TabIndex        =   52
         Tag             =   "PROD"
         Top             =   4080
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtrate 
         Height          =   375
         Left            =   1800
         TabIndex        =   6
         Tag             =   "PROD"
         Top             =   4080
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtqty2 
         Height          =   375
         Left            =   8640
         TabIndex        =   5
         Tag             =   "PROD"
         Top             =   3600
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtconverter 
         Height          =   375
         Left            =   4680
         TabIndex        =   53
         Tag             =   "PROD"
         Top             =   3600
         Visible         =   0   'False
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtqty 
         Height          =   375
         Left            =   1800
         TabIndex        =   4
         Tag             =   "PROD"
         Top             =   3600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin XButtons.XButton cmdaccept 
         Height          =   465
         Left            =   7920
         TabIndex        =   11
         Top             =   7440
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "FrmSubCont.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1248124
      End
      Begin XButtons.XButton cmddiscard 
         Height          =   465
         Left            =   9000
         TabIndex        =   54
         Top             =   7440
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Discard"
         Picture         =   "FrmSubCont.frx":03D2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1248124
      End
      Begin VB.Label Label34 
         BackStyle       =   0  'Transparent
         Caption         =   "Wo No"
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
         Left            =   360
         TabIndex        =   104
         Top             =   6840
         Width           =   1095
      End
      Begin VB.Label Label33 
         BackStyle       =   0  'Transparent
         Caption         =   "Entry mode"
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
         Left            =   360
         TabIndex        =   100
         Top             =   2400
         Width           =   1455
      End
      Begin VB.Shape Shape10 
         Height          =   8055
         Left            =   0
         Top             =   0
         Width           =   10335
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Issue No"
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
         Left            =   360
         TabIndex        =   76
         Top             =   4680
         Visible         =   0   'False
         Width           =   1455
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
         Left            =   7560
         TabIndex        =   75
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
         TabIndex        =   74
         Top             =   4080
         Width           =   855
      End
      Begin VB.Label Label29 
         BackStyle       =   0  'Transparent
         Caption         =   "operator"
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
         Left            =   4680
         TabIndex        =   73
         Top             =   5280
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "PO NO"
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
         Left            =   4680
         TabIndex        =   72
         Top             =   5760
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
         Left            =   7800
         TabIndex        =   71
         Top             =   4080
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
         Left            =   7800
         TabIndex        =   70
         Top             =   3600
         Visible         =   0   'False
         Width           =   975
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
         TabIndex        =   69
         Top             =   3720
         Width           =   855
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
         Left            =   5520
         TabIndex        =   68
         Top             =   240
         Width           =   1335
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
         Left            =   360
         TabIndex        =   67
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
         Left            =   360
         TabIndex        =   66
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
         Left            =   360
         TabIndex        =   65
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Store"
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
         Left            =   360
         TabIndex        =   64
         Top             =   1920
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
         Left            =   360
         TabIndex        =   63
         Top             =   3000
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
         Left            =   360
         TabIndex        =   62
         Top             =   3600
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
         Left            =   360
         TabIndex        =   61
         Top             =   4080
         Width           =   1455
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Process"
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
         Left            =   5880
         TabIndex        =   60
         Top             =   4680
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "Reason"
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
         Left            =   360
         TabIndex        =   59
         Top             =   5280
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Machine"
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
         Left            =   360
         TabIndex        =   58
         Top             =   5760
         Visible         =   0   'False
         Width           =   1215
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
         Left            =   360
         TabIndex        =   57
         Top             =   6240
         Width           =   1095
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   10320
         Y1              =   7320
         Y2              =   7320
      End
      Begin VB.Label lblSolidPercentage 
         BackStyle       =   0  'Transparent
         Caption         =   "Solid %"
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
         Left            =   7800
         TabIndex        =   56
         Top             =   4680
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label7 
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
         Left            =   4680
         TabIndex        =   55
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.ComboBox cmbParty 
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
      TabIndex        =   40
      Text            =   "cmbParty"
      Top             =   720
      Width           =   5415
   End
   Begin VB.TextBox TxtSlipNO 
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
      Left            =   1560
      TabIndex        =   36
      Top             =   1680
      Width           =   1575
   End
   Begin VB.Frame framefooter 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   0
      TabIndex        =   27
      Top             =   8475
      Width           =   13425
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   10080
         TabIndex        =   28
         Top             =   315
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "FrmSubCont.frx":092C
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   986154
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12285
         TabIndex        =   29
         Top             =   315
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmSubCont.frx":0E86
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   986154
      End
      Begin XButtons.XButton Cmdsave 
         Height          =   465
         Left            =   11160
         TabIndex        =   30
         Top             =   315
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmSubCont.frx":13E0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   986154
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   11160
         TabIndex        =   31
         Top             =   315
         Visible         =   0   'False
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "FrmSubCont.frx":193A
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   986154
      End
      Begin XButtons.XButton cmdAddon 
         Height          =   420
         Left            =   105
         TabIndex        =   39
         Top             =   315
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   741
         ForeColor       =   0
         Caption         =   "Addon"
         Picture         =   "FrmSubCont.frx":1E94
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   986154
      End
      Begin XButtons.XButton cmdAdjustchln 
         Height          =   420
         Left            =   1200
         TabIndex        =   84
         Top             =   315
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   741
         ForeColor       =   0
         Caption         =   "Adjust Against Challan No."
         Picture         =   "FrmSubCont.frx":4A2E
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   986154
      End
      Begin XButtons.XButton CmdOAAdjust 
         Height          =   420
         Left            =   4200
         TabIndex        =   92
         Top             =   315
         Visible         =   0   'False
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   741
         ForeColor       =   0
         Caption         =   "Adjust Against Order No."
         Picture         =   "FrmSubCont.frx":75C8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   986154
      End
      Begin XButtons.XButton CmdPrintAnn 
         Height          =   585
         Left            =   7680
         TabIndex        =   101
         Top             =   180
         Visible         =   0   'False
         Width           =   1590
         _ExtentX        =   2805
         _ExtentY        =   1032
         ForeColor       =   0
         Caption         =   "Print Annexure VI"
         Picture         =   "FrmSubCont.frx":A162
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   986154
      End
      Begin VB.Line Line3 
         X1              =   -480
         X2              =   15000
         Y1              =   0
         Y2              =   0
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
      Left            =   10200
      TabIndex        =   26
      Top             =   2160
      Width           =   1575
   End
   Begin SSLProd.printdoc printdocOLD 
      Height          =   3735
      Left            =   3240
      TabIndex        =   24
      Top             =   2760
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   6588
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
      ItemData        =   "FrmSubCont.frx":A6BC
      Left            =   11640
      List            =   "FrmSubCont.frx":A6C9
      Style           =   2  'Dropdown List
      TabIndex        =   23
      Top             =   720
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtwonumber 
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
      Left            =   5280
      TabIndex        =   21
      Top             =   2160
      Width           =   2295
   End
   Begin SSLProd.datecontrol DateDoc 
      Height          =   375
      Left            =   1560
      TabIndex        =   19
      Top             =   720
      Width           =   1695
      _ExtentX        =   2778
      _ExtentY        =   556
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
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   7680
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
      Left            =   1440
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   7680
      Width           =   1095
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
      Left            =   360
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   7680
      Width           =   1095
   End
   Begin VB.ComboBox cmbExciseType 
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
      ItemData        =   "FrmSubCont.frx":A6D6
      Left            =   5280
      List            =   "FrmSubCont.frx":A6E0
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   1200
      Width           =   2295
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
      Height          =   360
      Left            =   1560
      TabIndex        =   14
      Top             =   1200
      Width           =   1575
   End
   Begin XButtons.XButton CmdExit 
      Height          =   405
      Left            =   13020
      TabIndex        =   32
      Top             =   45
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "FrmSubCont.frx":A6FE
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   919676
   End
   Begin XButtons.XButton cmdProductDetail 
      Height          =   420
      Left            =   11880
      TabIndex        =   38
      Top             =   1200
      Visible         =   0   'False
      Width           =   435
      _ExtentX        =   767
      _ExtentY        =   741
      ForeColor       =   0
      ImageLeft       =   2.533
      Picture         =   "FrmSubCont.frx":AC58
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   919676
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridproduct 
      Height          =   4935
      Left            =   360
      TabIndex        =   80
      Top             =   2640
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   8705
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
   Begin SSLProd.datecontrol DateChln 
      Height          =   375
      Left            =   1560
      TabIndex        =   83
      Top             =   2160
      Width           =   1695
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin VB.Line Line2 
      X1              =   3360
      X2              =   3360
      Y1              =   480
      Y2              =   2640
   End
   Begin VB.Label lblMfg 
      BackStyle       =   0  'Transparent
      Caption         =   ":- "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5760
      TabIndex        =   91
      Tag             =   "Total"
      Top             =   7800
      Width           =   1215
   End
   Begin VB.Label lblConsume 
      BackStyle       =   0  'Transparent
      Caption         =   ":- "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9840
      TabIndex        =   90
      Tag             =   "Total"
      Top             =   7800
      Width           =   1095
   End
   Begin VB.Label lblMfg2 
      BackStyle       =   0  'Transparent
      Caption         =   "/ "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7080
      TabIndex        =   89
      Tag             =   "Total"
      Top             =   7800
      Width           =   1575
   End
   Begin VB.Label lblConsume2 
      BackStyle       =   0  'Transparent
      Caption         =   "/ "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   11160
      TabIndex        =   88
      Tag             =   "Total"
      Top             =   7800
      Width           =   1935
   End
   Begin VB.Label Label32 
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL QTY "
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
      Left            =   4200
      TabIndex        =   87
      Top             =   7800
      Width           =   1455
   End
   Begin VB.Label Label31 
      BackStyle       =   0  'Transparent
      Caption         =   "CONSUME"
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
      Left            =   8760
      TabIndex        =   86
      Top             =   7800
      Width           =   975
   End
   Begin VB.Label Label27 
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Left            =   7080
      TabIndex        =   85
      Tag             =   "Total"
      Top             =   7680
      Width           =   2655
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "DATE"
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
      Left            =   360
      TabIndex        =   82
      Top             =   2160
      Width           =   1695
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "EXCISE"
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
      TabIndex        =   81
      Top             =   1200
      Width           =   1695
   End
   Begin VB.Shape Shape9 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape8 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape7 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape6 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape5 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape4 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape3 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape1 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "PARTY"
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
      Index           =   1
      Left            =   3600
      TabIndex        =   37
      Top             =   720
      Width           =   2175
   End
   Begin VB.Label Label28 
      BackStyle       =   0  'Transparent
      Caption         =   "SLIP NO"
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
      Left            =   360
      TabIndex        =   35
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label lblheading 
      BackStyle       =   0  'Transparent
      Caption         =   "Mfg Entry"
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
      TabIndex        =   34
      Top             =   120
      Width           =   7695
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
      Left            =   9600
      TabIndex        =   33
      Top             =   120
      Width           =   3015
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   13455
   End
   Begin VB.Label Label23 
      BackStyle       =   0  'Transparent
      Caption         =   "QUICK PRODUCT"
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
      Left            =   8400
      TabIndex        =   25
      Top             =   2160
      Width           =   1695
   End
   Begin VB.Label Label22 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "SHIFT"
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
      Left            =   10440
      TabIndex        =   22
      Top             =   720
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "PO NO"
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
      Index           =   0
      Left            =   3600
      TabIndex        =   20
      Top             =   2160
      Width           =   2175
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Process/Operation"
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
      Left            =   2280
      TabIndex        =   13
      Top             =   240
      Width           =   2295
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "DOC NO."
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
      Left            =   360
      TabIndex        =   12
      Top             =   1200
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "DOC DATE"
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
      Left            =   360
      TabIndex        =   0
      Top             =   720
      Width           =   1935
   End
End
Attribute VB_Name = "FrmSubCont"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

    Public mOrdNumber As String, mPartyCode As String
    Public mprodOrdNumber As String
    Dim msqlstr As String
    Dim rsStock As New ADODB.Recordset, rsItemCode As New ADODB.Recordset, rstemp As New ADODB.Recordset
    Dim rsAllocation As New ADODB.Recordset
    Dim rsAddon As New ADODB.Recordset
    Dim entrymodep As String
    Dim mRow As Integer, mRowSel As Integer, mColSel As Integer
    Dim mColor As String, mGrade As String, mDenier As String, mThk As String
    Dim mWidth As String, mlength As String, mGuage As String
    Dim mExciseType                     As String
    Public EntryMode As String, mYearCode As String, mtype As String
    Public mprefix As String, msrl As String, mTempAlloc As String
    Dim mSno As String, i As Integer, x As Integer, mX As Integer
    Dim mProcess As String, mMachine As String, mLabour As String
    Dim mreason As String, mGodown As String, mDefGodown As String
    Dim mdefprocess As String, mdefgodowncode As String
    Dim mTempStock As String
    Dim mLastCycleStage As String, mCurrCycle As Integer
    Dim mLastCycle As Boolean, mWoParent As String
    Dim msOd As String, msThk As String, msLength As String
    Dim moOd As String, moThk As String, moLength As String
    Dim mLotQty As Currency, mLotQty2 As Currency, mWOReq As Boolean
    Dim mNegStock As String, mQcRequire As Boolean, mQcCheck As Boolean
    Public mUnit2 As String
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
    Public mICode As String
    Public mTempItemAddon As String
    Dim mFinishItem As String
    'Private Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long

Private Sub allocation_LostFocus()
    lblstock.Caption = GetStock(cmbItemCode.text, cmbGodown.text, "", allocation.AllocationString, TxtWoNumber.text)
End Sub
Private Sub cmbgodown_LostFocus()
    lblstock.Caption = GetStock(cmbItemCode.text, cmbGodown.text, "", allocation.AllocationString, TxtWoNumber.text)
End Sub
Private Sub cmbitemcode_Click()
    If gKnack = True Then
        
        '**********Add for IPX Entry Please Revmove for Production entry
        'Added on 23-12-2011 BY Ritesh
        If FindValue("Select IsNull(Code,'') From ItemMaster Where Code = '" + cmbItemCode.text + "'") = cmbItemCode.text Then
        'If FindValue("Select IsNull(Code,'') From WorkOrderStk where YearCode+Type+Prefix+Srl='" + txtwonumber.text + "' And Code='" + cmbItemCode.text + "'") = cmbItemCode.text Or FindValue("Select IsNull(Code,'') From WorkOrder where YearCode+Type+Prefix+Srl='" + txtwonumber.text + "' And Code='" + cmbItemCode.text + "'") = cmbItemCode.text Or InStr(mFinishItem + "-PR " + mFinishItem + "-PRF " + mFinishItem + "-PRB " + mFinishItem + "-AL " + mFinishItem + "-ALF " + mFinishItem + "-ALB " + mFinishItem + "-EL ", cmbItemCode.text) Or FindValue("Select IsNull(Code,'') From ItemMaster where Code='" + cmbItemCode.text + "'") = cmbItemCode.text Then
            OpenRsView rsItemCode, "ItemMaster", "Code='" + cmbItemCode.text + "'", , "QAReqd,Name,Unit,Code"
            If rsItemCode.EOF = False Then
                 mUnit2 = FindValue("Select Isnull(Unit1Code,'') From UnitConversion Where Code = ' " + cmbItemCode.text + "'")
                lblunit.Caption = rsItemCode.Fields("unit")
                If mUnit2 <> "" Then
                   cmbunit2.Visible = True
                   cmbunit2.text = mUnit2
                   txtqty2.Visible = True
                End If
                If rsItemCode!QAReqd = True Then mQcCheck = True
                If entrymodep = "Add" Then
                    mICode = cmbItemCode.text
                    cmbitemname.text = rsItemCode.Fields("name")
                    Call allocation.GetData(cmbItemCode.text)
                    If allocation.mGridRow > 0 Then
                        allocation.GetFirstRow
                    Else
                        If mQtyLock = False Then TxtQty.SetFocus
                    End If
                    cmbitemcode_Validate True
                End If
                FrmItemAddon.mItemCode = cmbItemCode.text
                FrmItemAddon.mSno = txtsno.text
                FrmItemAddon.SetData
            End If
            rsItemCode.Close
            cmbitemcode_Validate True
            'Call CheckUnit2(cmbItemCode.text)
        Else
            MsgBox "Item not found in workorder", vbOKOnly + vbInformation
        End If
    Else
        Dim mR1Code As String, mN1Code As String, mn2code As String, mn3code
        mR1Code = FindValue("SElect isnull(code,'') as Code from Workorder Where Branch='" + gBranch + "' And Yearcode+Type+Prefix+Srl = '" + FrmSubCont.TxtWoNumber.text + "' ")
        mN1Code = FindValue("Select isnull(F014+F016+F017+F018,'') as Code from Addon@p Where Branch='" + gBranch + "' And  Code = '" + mR1Code + "'") + mR1Code
        Call comboboxaddfromdata(cmbItemCode, "select code from itemmaster where flag='L' and CharIndex(Code,'" + mN1Code + "')<>0 or Code like 'SCR%' order by code", "code")
        If InStr(mN1Code, cmbItemCode.text) <> 0 Or Left(cmbItemCode, 3) = "SCR" Then
            Call comboboxaddfromdata(cmbitemname, "select name from itemmaster where flag='L' and Code = '" + cmbItemCode.text + "' order by name", "name")
            OpenRsView rsItemCode, "ItemMaster", "Code='" + cmbItemCode.text + "'", , "QAReqd,Name,Unit,Code"
            If rsItemCode.EOF = False Then
                cmbitemname.text = rsItemCode!Name
                lblunit.Caption = rsItemCode.Fields("unit")
                If rsItemCode!QAReqd = True Then mQcCheck = True
                If entrymodep = "Add" Then
                    cmbitemname.text = rsItemCode.Fields("name")
                    Call allocation.GetData(cmbItemCode.text)
                    If allocation.mGridRow > 0 Then
                        allocation.GetFirstRow
                    Else
                        If mQtyLock = False Then TxtQty.SetFocus
                    End If
                End If
                FrmItemAddon.mItemCode = cmbItemCode.text
                FrmItemAddon.mSno = txtsno.text
                FrmItemAddon.SetData
            End If
            rsItemCode.Close
            cmbitemcode_Validate True
            'Call CheckUnit2(cmbItemCode.text)
        Else
           MsgBox "Selected code is not match with WoCode"
        End If
    End If
End Sub
Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
    'If gKnack = True Then
    If KeyAscii = 13 And gKnack = True Then
        '**********Add for IPX Entry Please Revmove for Production entry
        'Added on 23-12-2011 BY Ritesh
        If FindValue("Select IsNull(Code,'') From Itemmaster where Code='" + cmbItemCode.text + "'") = cmbItemCode.text Then
        'If FindValue("Select IsNull(Code,'') From WorkOrderStk where YearCode+Type+Prefix+Srl='" + txtwonumber.text + "' And Code='" + cmbItemCode.text + "'") = cmbItemCode.text Or FindValue("Select IsNull(Code,'') From WorkOrder where YearCode+Type+Prefix+Srl='" + txtwonumber.text + "' And Code='" + cmbItemCode.text + "'") = cmbItemCode.text Then
            OpenRsView rsItemCode, "ItemMaster", "Code='" + cmbItemCode.text + "'", , "QAReqd,Name,Unit,Code"
            If rsItemCode.EOF = False Then
                mUnit2 = FindValue("Select Isnull(Unit1Code,'') From UnitConversion Where Code = ' " + cmbItemCode.text + "'")
                lblunit.Caption = rsItemCode.Fields("unit")
                If mUnit2 <> "" Then
                    cmbunit2.Visible = True
                    cmbunit2.text = mUnit2
                    txtqty2.Visible = True
                End If
                If rsItemCode!QAReqd = True Then mQcCheck = True
                If entrymodep = "Add" Then
                    cmbitemname.text = rsItemCode.Fields("name")
                    Call allocation.GetData(cmbItemCode.text)
                    If allocation.mGridRow > 0 Then
                        allocation.GetFirstRow
                    Else
                        If mQtyLock = False Then TxtQty.SetFocus
                    End If
                End If
                cmbitemcode_Validate True
                FrmItemAddon.mItemCode = cmbItemCode.text
                FrmItemAddon.mSno = txtsno.text
                FrmItemAddon.SetData
            End If
           rsItemCode.Close
        'Else
        '    MsgBox "Item not found in workorder", vbOKOnly + vbInformation
        End If
    Else
        
        If KeyAscii = 13 Then
        Dim mR1Code As String, mN1Code As String
        'mR1Code = FindValue("SElect isnull(code,'') as Code from Workorder Where Yearcode+Type+Prefix+Srl = '" + frmmfg.txtwonumber.text + "' ")
        'mN1Code = FindValue("Select isnull(F014+F016+F017+F018,'') as Code from Addon@p Where Code = '" + mR1Code + "'") + mR1Code
        'Call comboboxaddfromdata(cmbItemCode, "select code from itemmaster where flag='L' and CharIndex(Code,'" + mN1Code + "')<>0 or Code like 'SCR%' order by code", "code")
        'If InStr(mN1Code, cmbItemCode.text) <> 0 Or Left(cmbItemCode, 3) = "SCR" Then
            Call comboboxaddfromdata(cmbitemname, "select name from itemmaster where flag='L' and Code = '" + cmbItemCode.text + "' order by name", "name")
            OpenRsView rsItemCode, "ItemMaster", "Code='" + cmbItemCode.text + "'", , "QAReqd,Name,Unit,Code"
            If rsItemCode.EOF = False Then
                cmbitemname.text = rsItemCode!Name
                lblunit.Caption = rsItemCode.Fields("unit")
                If rsItemCode!QAReqd = True Then mQcCheck = True
                If entrymodep = "Add" Then
                    cmbitemname.text = rsItemCode.Fields("name")
                    Call allocation.GetData(cmbItemCode.text)
                    If allocation.mGridRow > 0 Then
                        allocation.GetFirstRow
                    Else
                        If mQtyLock = False Then TxtQty.SetFocus
                    End If
                End If
                FrmItemAddon.mItemCode = cmbItemCode.text
                FrmItemAddon.mSno = txtsno.text
                FrmItemAddon.SetData
            End If
            rsItemCode.Close
            cmbitemcode_Validate True
            'Call CheckUnit2(cmbItemCode.text)
        'Else
        '   MsgBox "Selected code is not match with WoCode"
        'End If
        End If
    End If
End Sub

Private Sub cmbitemcode_Validate(Cancel As Boolean)
    lblstock.Caption = GetStock(cmbItemCode.text, cmbGodown.text, "", allocation.AllocationString, TxtWoNumber.text)
    Dim mFindSecond As String
    mFindSecond = FindValue("select unit1code from unitconversion where code='" + cmbItemCode.text + "'")
    If mFindSecond <> "" And UCase(mFindSecond) <> UCase(lblunit.Caption) Then
        Call comboboxaddfromdata(cmbunit2, "select unit1code from unitconversion where code='" + cmbItemCode.text + "'", "unit1code")
        txtconverter.Visible = False
        txtqty2.Visible = True
        labelqty.Visible = True
        cmbunit2.Visible = True
        cmbunit2.ListIndex = 0
    Else
        txtconverter.Visible = False
        txtqty2.Visible = False
        labelqty.Visible = False
        cmbunit2.Visible = False
    End If
    If gCompany = "PARIKH" And gKnack = False Then
        lblSolidPercentage.Visible = True
        txtSolidPercentage.Visible = True
        txtSolidPercentage.text = FindValue("Select IsNull(F021,'') From Addon@P where Code='" + cmbItemCode.text + "'")
    End If
End Sub

Private Sub cmbitemname_Click()
    If gKnack = False Then Exit Sub
    cmbItemCode.text = FindValue("Select IsNull(Code,'') From ItemMaster where Name='" + cmbitemname.text + "'")
    If cmbItemCode.text <> "" Then cmbitemcode_Click
End Sub

Private Sub cmbitemname_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And gKnack = False Then
        'cmbitemcode_Validate True
        Call CheckUnit2(cmbItemCode.text)
    End If
End Sub

Private Sub cmbParty_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtquickprod.SetFocus
    End If
End Sub

Private Sub cmbunit2_KeyPress(KeyAscii As Integer)
    cmbunit2.text = ""
    Call allocation.UnitConvertion(cmbItemCode.text, mtype, mprefix, msrl, txtsno.text, TxtQty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, False)
End Sub
Private Sub cmdaddon_Click()
    If UCase(gEntrymode) <> "ADD" Then FrmAddon.GetDataEdit
    FrmAddon.Show vbModal
End Sub
Private Sub cmdAdjustchln_Click()
    Dim mPartyCode As String
    If cmbParty.text <> "" Then
        With frmpickdata
            .Tag = "ISSUEPICKUP"
            .cmdSelectAll.Visible = True
            Dim mPStore As String
            mPartyCode = FindValue("Select Isnull(Code,'') From Master Where Name ='" + cmbParty.text + "'")
            mPStore = FindValue("Select Code From Stores Where Branch='" + gBranch + "' And AssociateCode = (Select Code from Master Where Name = '" + cmbParty.text + "')")
                If gSubtype = "FS" Then
                    .mRepStr = "Select I.YearCode+I.Type+I.Prefix+I.Sno+I.Srl,I.Type,I.Prefix,I.Srl as Ino," _
                     & "   Convert(Char(10), i.DocDate, 103) As DDate,  I.Sno," _
                     & "   I.Code, P.Name, I.Qty,I.Batch,I.Chlnnumber,I.Pending,I.Ordnumber FROM Stock I Inner JOin ItemMaster P On I.Code=P.Code WHERE I.Branch='" + gBranch + "'" _
                     & "  And I.SubType = 'IS' And I.Party = '" + mPartyCode + "'  And Left(I.Authorise,1)='A'  And abs(i.Qty)-isnull((Select isnull(abs(sum(Qty)),0) as Qty From Stock s1 Where Branch ='" + gBranch + "' And Subtype = 'FS' And Cast(Narr as varchar(33)) =I.YearCode+I.Type+I.Prefix+I.Sno+I.Srl),0)>0" _
                     & "  Order by I.DocDate"
                ElseIf gSubtype = "IS" Then
                        .mRepStr = "Select I.YearCode+I.Type+I.Prefix+I.Sno+I.Srl,I.Type,I.Prefix,I.Srl as Ino,Convert(Char(10), i.DocDate, 103) As DDate,I.Sno,I.Code, P.Name, " _
                         & " I.OrdNumber , " _
                         & " I.Qty,I.Batch,I.Chlnnumber,I.Pending FROM Stock I,ItemMaster P" _
                         & " WHERE I.Branch='" + gBranch + "'" _
                         & " And I.Code=P.Code And P.Flag='L' And Left(I.Authorise,1)='A'  And I.Pending>0" _
                         & " And I.Qty>0 And I.SubType = 'FS' And I.Party = '" + mPartyCode + "' Order by I.DocDate"
                    
                End If
                .mMultiSelect = True
                .Show vbModal
                If .Tag <> "" Then
                        Dim rsStock1 As New ADODB.Recordset, mIssue As String
                        rsStock1.CursorLocation = adUseClient
                        msqlstr = "Select * from Stock where Branch = '" + gBranch + "' And Yearcode+Type+Prefix+Sno+Srl in (" + .Tag + ") and Qty<>0"
                        rsStock1.Open msqlstr, CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
                        If rsStock1.EOF <> True Then
                            'rsStock1.MoveFirst
                            Do While rsStock1.EOF <> True
                                rsStock.Open "Select * from " + mTempStock + " Where 1 = 2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
                                With rsStock
                                 .AddNew
                                 Call NullValueChange(rsStock)
                                 !Code = rsStock1!Code
                                 If cmbExciseType.text = "EXCISABLE" Then
                                     !Exciseas = 2
                                 Else
                                     !Exciseas = 0
                                 End If
                                 !Yearcode = gYearcode
                                 !MainType = "IV"
                                 !SubType = gSubtype
                                 !Type = mtype
                                 !Prefix = mprefix
                                 !srl = msrl
                                 !Branch = gBranch
                                 mSno = FindValue("Select Max(Isnull(Sno,'')) From " + mTempStock + "")
                                 
                                 If mSno = "" Then
                                    mSno = "10001"
                                 End If
                                 
                                 !Party = FindValue("Select Code From Master Where Name = '" + cmbParty.text + "'")
                                 Dim xsno As String
                                 
                                 If mSno = FindData("" + mTempStock + "", "Sno", "Sno = '" + mSno + "'") Then
                                      !sno = Trim(Str(Val(mSno + 1)))
                                 Else
                                      !sno = mSno
                                 End If
                                 
                                 !notinstock = 0
                                 lblunit.Caption = rsStock1!Unit
                                 !QcDone = 1
                                 !Narr = rsStock1!Yearcode + rsStock1!Type + rsStock1!Prefix + rsStock1!sno + rsStock1!srl
                                 Dim mNarr As String
                                 'If i = 1 Then
                                 mNarr = rsStock1!Yearcode + rsStock1!Type + rsStock1!Prefix + rsStock1!sno + rsStock1!srl
                                 'Else
                                 '    mNarr = mNarr + "~" + rsStock1!Yearcode + rsStock1!Type + rsStock1!Prefix + rsStock1!sno + rsStock1!srl
                                 'End If
                                 'CnnDatabase.Execute "Update " + mTempStock + " Set Narr = '" + mNarr + "' Where Qty>0 "
                                 !IssueNo = mNarr
                                 !CurrName = "INR"
                                 !CurrRate = 1
                                 
                                 Dim mPendingQty As Double, mPendingQty2 As Double
                                
                                If gSubtype = "IS" Then
                                        !Qty = Val(TxtQty.text)
                                        !Qty2 = Val(txtqty2.text)
                                Else
                                    mPendingQty = 0
                                    mPendingQty2 = 0
                                    Dim mRecOpen As New ADODB.Recordset
                                        mRecOpen.Open "Select isnull(abs(sum(Qty)),0) as Qty, isnull(abs(sum(Qty)),0) as Qty2 From Stock s1 Where Branch ='HO' And Subtype = 'FS' And Cast(Narr as varchar(33)) ='" + mNarr + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                        If mRecOpen.EOF <> True Then
                                            If Val(mRecOpen!Qty) = 0 Then
                                                'MsgBox " Actual Qty " + " & cstr(mRecOpen!Qty) & ", vbOKOnly
                                                mPendingQty = Val(rsStock1!Qty) * -1
                                                mPendingQty2 = Val(rsStock1!Qty2) * -1
                                                'MsgBox " Actual Pending " + " & cstr(mPendingQty) & ", vbOKOnly
                                            Else
                                                mPendingQty = Abs(Val(rsStock1!Qty)) - Val(mRecOpen!Qty)
                                                mPendingQty2 = Abs(Val(rsStock1!Qty2)) - Val(mRecOpen!Qty2)
                                            End If
                                        Else
                                            mPendingQty = Val(rsStock1!Qty) * -1
                                            mPendingQty2 = Val(rsStock1!Qty2) * -1
                                        End If
                                       mRecOpen.Close
                                        
                                        
                                        !Qty = Val(mPendingQty)
                                        !Qty2 = Val(mPendingQty2)
                                End If
                                
                                ' !Qty = Abs(Val(rsStock1!Pending))
                                ' !Qty2 = Abs(Val(rsStock1!Qty2))
                                 
                                 !Unit = rsStock1!Unit
                                 !PerUnit = rsStock1!PerUnit
                                 !Rate = Val(rsStock1!Rate)
                                 !Amt = Val(rsStock1!Amt)
                                 !UnitRate = Val(rsStock1!UnitRate)
                                 !Shift = rsStock1!Shift
                                 !rateper = rsStock1!rateper
                                 'Store Add from party
                                 Dim mStore As String
                                ' mStore = FindValue("Select Code From Stores Where Branch='" + gBranch + "' And AssociateCode = (Select Code from Master Where Name = '" + cmbParty.text + "')")
                                 !Store = mdefgodowncode
                                 !zQty = Trim(Str(Val(!Qty)))
                                 !mfgdate = datemfg.mDocDate
                                 !ExpDate = dateexpiry.mDocDate
                                 !chlndate = DateChln.mDocDate
                                 !Taxable = txtamt.text
                                 !acceptedqty = !Qty
                                 !Pending = 0
                                 !Authorise = "A01"
                                 !AuthIds = gUser
                                 !prodate = DateDoc.mDocDate
                                 !HWSerial = gHWSerial
                                 !HWSerial2 = gHWSerial2
                                 !Cancelled = 0
                                 !FirstSNo = IIf(mRowSel = 1, 1, 0)
                                 !reasoncode = mreason
                                 '!processcode = cmbProcess.text
                                 !EmpID = mLabour
                                 !ChlnNumber = TxtSlipNO.text
                                 !OrdNumber = rsStock1!OrdNumber
                                 !Wonumber = rsStock1!Wonumber
                                 !EnteredBy = gUser
                                 
                                 'If txtbatch.text = "" Then !Batch = rsStock1!Batch
                                 !Batch = rsStock1!Batch
                                 Call allocation.GetData(rsStock!Code)
                                 Call allocation.PickDataFromTable(rsStock1)
                                 Call allocation.SaveData(rsStock)
                                 .Update
                                 rsStock.Close
                                 End With
                                rsStock1.MoveNext
                                'Next
                              Loop
                        'End With
                        End If
                        rsStock1.Close
                End If
            End With
            Unload frmpickdata
    Else
            MsgBox "Party Not Selected", vbOKOnly + vbInformation
    End If
        
        Call griddataentrysetting("DataEntry - MFG Process", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch='" + gBranch + "' order by sno", gridproduct)
        lblMfg.Caption = ":- "
        lblConsume.Caption = ":- "
        lblMfg2.Caption = "/ "
        lblConsume2.Caption = "/ "
        'lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
        'lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty)),0) from " + mTempStock + " where Qty<0")))
        'lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
        'lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty2)),0) from " + mTempStock + " where Qty<0")))
        
        lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit='Kgs' Then Qty Else Qty2 End),0) from " + mTempStock + " where Qty>0")))
        lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(case when Unit='Kgs' Then Qty Else Qty2 End)),0) from " + mTempStock + " where Qty<0")))
        lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit='Kgs' Then Qty2 Else Qty End),0) from " + mTempStock + " where Qty>0")))
        lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Case when Unit='Kgs' then Qty2 Else Qty End)),0) from " + mTempStock + " where Qty<0")))
End Sub
Private Sub cmdBatch_Click()
    If optconsume.Value = False Then Exit Sub
    If cmbItemCode.text = "" Then Exit Sub
    mGodown = FindValue("Select IsNull(Code,'') from Stores where name='" + cmbGodown.text + "' and Branch='" + gBranch + "'")
    If mGodown = "" Then
        MsgBox "Store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If

    '.mRepStr = " from Stock" & _
    '    " where Stock.code='" + cmbitemcode.text + "'" & _
    '    " and ((SELECT SUM(qty) FROM stock AS s WHERE code = batchopen.code AND batch = batchopen.batch) > 0)" & _
    '    " GROUP BY BatchOpen.Code,BatchOpen.Batch"
    With frmpickdata
        .Tag = "Batch"
        '.mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate,Code,IsNull((Select Name from ItemMaster where code=Stock.Code),'') as [Product Name] from Stock where Store='" + mDefaultStore + "' And NotinStock=0 And Left(WONumber,19)='" + Left(txtwonumber.text, 19) + "' And Right(WONumber,6)='" + Right(txtwonumber.text, 6) + "'  " + IIf(mIndentItem <> "", " And Code='" + mIndentItem + "'", " And Code in (" + mFinishItem + ")") + " Group By Batch,ExpDate,MfgDate,Code Having(Sum(Qty))>0 Order by [Product Name],Batch"
        .mRepStr = "Select Batch,Sum(Qty) as Qty,Sum(Qty2) as Qty2  from Stock where Branch='" + gBranch + "' And  Code='" + cmbItemCode.text + "' and Store='" + mGodown + "' And NotinStock=0 Group By Batch  Having(Sum(Qty))>0 Order by Batch"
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
    cmbParty.Enabled = True
    TxtWoNumber.Enabled = True
    TxtWoNumber.Locked = False
    TxtWoNumber.text = ""
    DeleteData mTempStock, ""
    DeleteData mTempItemAddon, ""
    DeleteData mTempAlloc, ""
    lblMfg.Caption = "--Not Calc--"
    lblMfg2.Caption = "--Not Calc--"
    lblConsume.Caption = "--Not Calc--"
    lblConsume2.Caption = "--Not Calc--"
     Call griddataentryheadingset("DataEntry - MFG Process", gridproduct)
End Sub
Private Sub CmdOAAdjust_Click()
    If cmbParty.text <> "" Then
        
            With frmpickdata
            If gType = "ISU" Then
                .Tag = "SalesOrder"
            Else
                .Tag = "POrder"
            End If
            .cmdSelectAll.Visible = True
            mPartyCode = FindValue("Select Isnull(Code,'') From Master Where Name ='" + cmbParty.text + "'")
            '.mRepStr = ""
            '.mRepCode = "PICKDATA - PURCHASE ORDER"
            .mMultiSelect = True
            .Show vbModal
                If .Tag <> "" Then
                    mOrdNumber = .Tag
                    If mOrdNumber <> "" Then
                             Dim rsOANoUpdate As New ADODB.Recordset
                             Dim mOARec As New ADODB.Recordset
                             If UCase(gEntrymode) = "ADD" Then
                                 mOARec.Open "Select * From Ordersstk Where Branch = '" + gBranch + "' And Yearcode+Type+Prefix+Sno+srl in (" + mOrdNumber + ")  And Branch = '" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly
                             ElseIf Len(mOrdNumber) > 16 And UCase(gEntrymode) = "EDIT" Then
                                 mOARec.Open "Select * From Ordersstk Where Branch = '" + gBranch + "' And Yearcode+Type+Prefix+Sno+srl in (" + mOrdNumber + ")  And Branch = '" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly
                             Else
                                 mOARec.Open "Select * From Ordersstk Where Branch = '" + gBranch + "' And Yearcode+Type+Prefix+Sno+srl in ('" + mOrdNumber + "')  And Branch = '" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly
                             End If
                             If mOARec.EOF <> True Then
                                 mOARec.MoveFirst
                                 Do While mOARec.EOF <> True
                                     Dim OANO As String
                                     OANO = mOARec!Yearcode + mOARec!Type + mOARec!Prefix + mOARec!sno + mOARec!srl
                                     If gSubtype = "IS" And gType = "ISU" Then
                                        msqlstr = "Update " + mTempStock + " Set OrdNumber = '" + OANO + "' Where Qty < 0 And Code = '" + mOARec!Code + "' And xThickNess = '" + mOARec!Xthickness + "' And xWidth = '" + mOARec!xWidth + "' And xColor = '" + mOARec!xcolor + "' And xGrade = '" + mOARec!xGrade + "' And xGuage = '" + mOARec!xguage + "' And xLength = '" + mOARec!xLength + "'"
                                     Else
                                        msqlstr = "Update " + mTempStock + " Set OrdNumber = '" + OANO + "' Where Qty > 0 And Code = '" + mOARec!Code + "' And xThickNess = '" + mOARec!Xthickness + "' And xWidth = '" + mOARec!xWidth + "' And xColor = '" + mOARec!xcolor + "' And xGrade = '" + mOARec!xGrade + "' And xGuage = '" + mOARec!xguage + "' And xLength = '" + mOARec!xLength + "'"
                                     End If
                                     rsOANoUpdate.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
                                     mOARec.MoveNext
                                 Loop
                             End If
                        
                             Call griddataentrysetting("DataEntry - MFG Process", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch='" + gBranch + "' order by sno", gridproduct)
                             lblMfg.Caption = ":- "
                             lblConsume.Caption = ":- "
                             lblMfg2.Caption = "/ "
                             lblConsume2.Caption = "/ "
                             'lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
                             'lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty)),0) from " + mTempStock + " where Qty<0")))
                             'lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
                             'lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty2)),0) from " + mTempStock + " where Qty<0")))
                             
                             lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit='Kgs' Then Qty Else Qty2 End),0) from " + mTempStock + " where Qty>0")))
                             lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(case when Unit='Kgs' Then Qty Else Qty2 End)),0) from " + mTempStock + " where Qty<0")))
                             lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit='Kgs' Then Qty2 Else Qty End),0) from " + mTempStock + " where Qty>0")))
                             lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Case when Unit='Kgs' then Qty2 Else Qty End)),0) from " + mTempStock + " where Qty<0")))
                    End If
                End If
            End With
        Unload frmpickdata
        
    Else
            MsgBox "Party Not Selected", vbOKOnly + vbInformation
    End If
End Sub

Private Sub cmdprint_Click()
    printdoc.getdesigndata gSubtype
    printdoc.Top = (FrmSubCont.Height - printdoc.Height) / 2
    printdoc.Left = (FrmSubCont.Width - printdoc.Width) / 2
    printdoc.Visible = True
End Sub

Private Sub CmdPrintAnn_Click()
    FrmSubCont.Enabled = False
    FrmPrintAnn.Show
    
End Sub

Private Sub cmdprodaddon_Click()
    If cmbItemCode.text = "" Then
        MsgBox gSal + " Please select item code first", vbOKOnly + vbInformation
        Exit Sub
    End If
    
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
    mSno = gridproduct.TextMatrix(gridproduct.RowSel, 1)
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from " + mTempStock + " where sno='" + mSno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        entrymodep = "Edit"
        frameproduct.Visible = True
        txtsno.text = rsStock!sno
        cmbItemCode.text = rsStock!Code
        Call allocation.GetData(cmbItemCode.text)
        cmbitemcode_Validate False
        cmbItemCode.Locked = True
        Call allocation.editdata(rsStock)
        cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
        txtprodnarr.text = rsStock!Narr
        Call TxtQty.GetData(Abs(rsStock!Qty))
        Call txtqty2.GetData(Abs(rsStock!Qty2))
        lblunit.Caption = FindValue("Select IsNull(Unit,'') From ItemMaster where Code='" + rsStock!Code + "'")
        Call txtrate.GetData(Abs(rsStock!Rate))
        Call txtamt.GetData(rsStock!Amt)
        Call txtper.GetData(rsStock!rateper)
        txtbatch.text = rsStock!Batch
        mGodown = FindValue("select name from stores where code='" + rsStock!Store + "' and branch='" + gBranch + "'")
        If rsStock!Qty < 0 Then optconsume.Value = True
        If rsStock!Qty > 0 Then optmfg.Value = True
        If mGodown <> "" Then cmbGodown.text = mGodown
        txtprodnarr.text = rsStock!Narr
        '  .Fields("batch") = IIf(txtbatch.text <> "", txtbatch.text, "")
        ' .Fields("mfgdate") = datemfg.mdocdate
        ' .Fields("expdate") = dateexpiry.mdocdate
        '.Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
        '.Fields("unit2") = IIf(lblunit1.Visible = True, lblunit1.Caption, "")
        mLabour = FindValue("select ename+' '+efname+' '+esname from employee where empid='" + rsStock!EmpID + "'")
        mreason = FindValue("select reason from reasonmas where code='" + rsStock!reasoncode + "'")
        If mLabour <> "" Then cmblabour.text = mLabour
        If mreason <> "" Then cmbreason.text = mreason
        'cmbprocess.text = rsStock!processcode
        'If Trim(rsStock!Machine) <> "" Then cmbprodmachine.text = rsStock!Machine
        txtprodwonumber.text = rsStock!Wonumber
        mprodOrdNumber = rsStock!OrdNumber
        txtProdOrd.text = rsStock!OrdNumber
        If mQtyLock = True Then TxtQty.enableyesno False
        'If mAutoTransfer = True Then cmdTransfer.Tag = rsStock!QtyEqsn
        allocation.PickDataFromTable rsStock
        'If mAutoTransfer = True Then cmdTransfer.Enabled = True
        If gCompany = "PARIKH" Or gCompany = "KNACK" Then cmdbatch.Enabled = False
        lblstock.Caption = GetStock(rsStock!Code, "", rsStock!Store, allocation.AllocationString, TxtWoNumber.text)
        allocation.GridEnable False
        
    End If
    rsStock.Close
End Sub

Private Sub cmdProdDelete_Click()
    mSno = gridproduct.TextMatrix(gridproduct.RowSel, 1)
    DeleteData mTempStock, "", " Sno='" + mSno + "'"
    Call griddataentrysetting("DataEntry - MFG Process", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch='" + gBranch + "' order by sno", gridproduct)
    lblMfg.Caption = ":- "
    lblConsume.Caption = ":- "
    lblMfg2.Caption = "/ "
    lblConsume2.Caption = "/ "
    'lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
    'lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty)),0) from " + mTempStock + " where Qty<0")))
    'lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
    'lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty2)),0) from " + mTempStock + " where Qty<0")))
    
    lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit='Kgs' Then Qty Else Qty2 End),0) from " + mTempStock + " where Qty>0")))
    lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(case when Unit='Kgs' Then Qty Else Qty2 End)),0) from " + mTempStock + " where Qty<0")))
    lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit='Kgs' Then Qty2 Else Qty End),0) from " + mTempStock + " where Qty>0")))
    lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Case when Unit='Kgs' then Qty2 Else Qty End)),0) from " + mTempStock + " where Qty<0")))

End Sub

Private Sub cmdProductDetail_Click()
    FrmProductInfo.Tag = TxtWoNumber.text
    FrmProductInfo.Show vbModal
End Sub



Private Sub cmdTransfer_Click()
    'Update selected store & qty in
    'Stock.ProNumber =100002^23.233~100032^1000.33~
    'Stock.IssueNumber = Goods transfer entry no. which generate from pro Number
    
    If optmfg.Value <> True Then
        MsgBox gSal + " only applicable for mfg. entry", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If cmbGodown.ListIndex = -1 Then
        MsgBox "Dear " + gUser + ", Select godown first", vbOKOnly + vbInformation
        cmbGodown.SetFocus
        Exit Sub
    End If
    
    With FrmTransferAt
        For i = 0 To 2
            .CmbStore(i).ListIndex = -1
            .cmbType(i).ListIndex = -1
            .TxtQty(i).text = 0
        Next
       ' If InStr(cmdTransfer.Tag, "~") <> 0 Then
       '     .Tag = cmdTransfer.Tag
       ' Else
        '    .Tag = ""
       ' End If
        .mFixType = FindValue("Select IsNull(Code,'') from DocTypes where Branch='" + gBranch + "' and SubType='GT' and DefaultStore=IsNull((Select Code from Stores where Branch='" + gBranch + "' And Name='" + cmbGodown.text + "'),'')")
        .mQty = TxtQty.text
        .Show vbModal
        'Tag = FrmTransferAt.Tag
        '1cmdTransfer'00002^23.233*GTN~100032^1000.33*GTX~
    End With
    Unload FrmTransferAt
End Sub

'Private Sub CmdWeight_Click()
'    Dim mWeieght As String
'    mWeieght = ReadFile("C:\TFATWEIGHT.txt", "")
'    txtqty.GetData (Abs(Val(mWeieght)) * 0.01) - Val(txtCoreWeight.text)
'End Sub

Private Sub DateDoc_Validate(Cancel As Boolean)
    DateDoc.GetmDate
    If CheckPeriodLock(mtype, Format(DateDoc.mDate, "dd-mmm-yyyy")) = True Then
        DateDoc.datesetfocus
        Exit Sub
    End If
End Sub

Private Sub Form_Load()
    frmmain.MousePointer = vbHourglass
    'Call formsetting(frmmfg)
    formcenter FrmSubCont
    Call DateDoc.getdate(Date)
    Call dateexpiry.getdate(Date)
    Call datemfg.getdate(Date)
    Call DateChln.getdate(Date)
    'datedoc.getdate ("12-04-2009")  '''jjj
    
    mToStore = GetToStoreCode(gType)
    'Call excise.variabledefine(gYearcode, "IC", mtype, mprefix, msrl)
    'excise.getdataexcise
    
    ' for annexure VI print
        If gType = "ISU" Then
            CmdPrintAnn.Visible = True
        End If
    ' for job by us pankaj 28-10-12
    If gCompany = "SURAJ" Then
        If gSubtype = "FS" Then
            cmdAdjustchln.Visible = True
            CmdOAAdjust.Visible = False
            cmbExciseType.text = "NON-EXCISABLE"
        End If
        If gType = "ISU" And gSubtype = "IS" Then
            cmdAdjustchln.Visible = True
            CmdOAAdjust.Visible = True
            cmbExciseType.text = "NON-EXCISABLE"
            
        End If
    End If
    
    DateDoc.periodcheck = "YES"
    mtype = gType
    mYearCode = gYearcode
    EntryMode = gEntrymode
    mAutoTransfer = False
    If UCase(gEntrymode) = "EDIT" Then
        msrl = gSrl
        mYearCode = gYearcode
        mprefix = gPrefix
        mtype = gType
    End If
    'Call comboboxaddfromdata(cmbprocess, "select ProcessCode from ProcessMaster where branch='" + gbranch + "' order by code", "ProcessCode")
    'Modify by Ritesh on 27-Jul-2011
    'If cmbExcise.text = "Entry" Then
    '   cmdexcise.Visible = True
    'End If
    
    Call comboboxaddfromdata(cmbGodown, "select Name from Stores where branch='" + gBranch + "' order by Name", "Name")
    
    'Call comboboxaddfromdata(cmblabour, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
    Call comboboxaddfromdata(cmbreason, "select reason from reasonmas where type='Stock Adjustment Reasons' order by reason", "reason")
    Call txtboxtextblank(FrmSubCont)
    Call griddataentryheadingset("DataEntry - MFG Process", gridproduct)
    'If gType = "RFS" Or gType = "ISU" Then
        comboboxaddfromdata cmbParty, "Select name from master where flag='L' and BaseGr in ('S','D','U') order by name", "Name"
    'Else
     '   comboboxaddfromdata cmbParty, "Select Name From Master where Code In (Select distinct AssociateCode from Stores where Branch='" + gBranch + "' And Ltrim(Rtrim(AssociateCode))<>'')", "Name"
    'End If
    'comboboxaddfromdata cmbParty, "Select Name From Master where Name Like '%(JOB)%'", "Name"
    
    
    
    defaultvariable
    'If cmbprocess.ListCount <> 0 Then cmbprocess.ListIndex = 0
    mTempStock = TempFileCreate("stock", "")
    mTempAlloc = tempfileallocation
    mTempItemAddon = TempFileCreate("Addon@D", "")
    'cmbshift.ListIndex = 0
    
    If UCase(gEntrymode) <> "ADD" Then GetDataEdit
    frmmain.MousePointer = vbDefault
    
    mInkType = False
    If Dir(App.Path + "\TfatInkType.Inf") <> "" Then
        Dim mStr As String
        mStr = ReadFile(App.Path + "\TfatInkType.Inf", "")
        If InStr(mStr, mtype) <> 0 Then mInkType = True
    End If
    
  '  If gCompany = "PARIKH" And gKnack = False Then
  '      lblDesign.Visible = True
  '      cmbDesign.Visible = True
  '      comboboxaddfromdata cmbDesign, "Select Distinct Code from " + gnTfatSet + ".Dbo.TfatFormats where subtype='MP' order by code", "Code"
  '      If cmbDesign.ListCount > 0 Then cmbDesign.ListIndex = 0
  '      For i = 0 To cmbDesign.ListCount - 1
  '          cmbDesign.ListIndex = i
  '          If cmbDesign.text = "Parikh - Mfg Barcode Printing" Then Exit For
  '      Next
  '  End If
    
    'If Dir(App.Path + "\TfatMfgTimeValidate.Inf") <> "" Then
    '    Dim mFile As String
    '    mFile = ReadFile(App.Path + "\TfatMfgTimeValidate.Inf", "")
        'If InStr(mFile, gType) <> 0 Then cmdTimeValidate.Visible = True
    '    Load FrmTimeValidate
    'End If
    
    Load FrmItemAddon
    FrmItemAddon.mtempaddon = mTempItemAddon
    FrmItemAddon.msubtype = gSubtype
    FrmItemAddon.mtype = gType
    
    Load FrmAddon
    FrmAddon.msubtype = gSubtype
    FrmAddon.mtype = gType
    FrmAddon.SetData
    
    If lblMfg.Caption = ":- " Then lblMfg.Caption = "--Not Calc--"
    If lblMfg2.Caption = "/ " Then lblMfg2.Caption = "--Not Calc--"
    If lblConsume.Caption = ":- " Then lblConsume.Caption = "--Not Calc--"
    If lblConsume2.Caption = "/ " Then lblConsume2.Caption = "--Not Calc--"
    
    If UCase(gEntrymode) = "PRINT" Then
        cmdSave.Enabled = False
        cmdAddon.Enabled = False
        cmdCancel.Enabled = False
        cmdprodadd.Enabled = False
        cmdprodchange.Enabled = False
        cmdproddelete.Enabled = False
        cmdAdjustchln.Enabled = False
        CmdOAAdjust.Enabled = False
    End If
    
    'cmdTimeValidate.Tag = ""
End Sub

Private Sub Form_Activate()
    If gCompany <> "PARIKH" Or mInkType = True Then
       ' txtParentBatch.Visible = False
       ' lblParentBatch.Visible = False
    End If
    DateDoc.datesetfocus
End Sub
Private Sub allocation_nextsetfocus()
    If mQtyLock = False Then TxtQty.SetFocus
End Sub
Private Sub cmbmachine_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdprodadd.SetFocus
End Sub

Private Sub cmbmachineprod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmbreason.SetFocus
End Sub

Private Sub cmbprocess_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdprodadd.SetFocus
End Sub

Private Sub cmbprodmachine_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtprodnarr.SetFocus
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
        MsgBox "Dear " + gUser + ", No godown select", vbOKOnly + vbInformation
        If cmbGodown.Enabled = True Then cmbGodown.SetFocus
        Exit Sub
    End If
    If TxtQty.text = 0 Then
        If mQtyLock = False Then TxtQty.SetFocus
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
    If gCompany <> "SURAJ" Then
        If txtbatch.text <> "" Then
            If FindValue("Select IsNull(Code,'') From Stock where Code='" + cmbItemCode.text + "' And Batch='" + txtbatch.text + "'") <> cmbItemCode.text Then
                MsgBox "Entered batch not match this product code", vbOKOnly + vbInformation
                Exit Sub
            End If
        End If
    End If
    
    If FrmItemAddon.CheckValidations() = False Then Exit Sub
    
    Dim mSecondUnit As String
    
    mGodown = FindValue("select code from stores where name='" + cmbGodown.text + "' and Branch='" + gBranch + "'")
    mLabour = FindValue("select empid from employee where ename+' '+efname+' '+esname='" + cmblabour.text + "'")
    mreason = FindValue("select code from reasonmas where reason='" + cmbreason.text + "'")
    mreason = FindValue("select code from reasonmas where reason='" + cmbreason.text + "'")
    mSecondUnit = FindValue("Select Isnull(SecondUnit,0) From Itemmaster Where Code = '" + cmbItemCode.text + "'")
    'Other Issue
    
    
    
    If mNegStock <> "" And optconsume.Value = True And gCompany = "SURAJ" Then
        If FindValue("Select isnull(Stocking,'') from Itemmaster Where code='" + cmbItemCode.text + "'") <> "5" Then
            If mNegStock <> "" And gCompany = "SURAJ" Then
                If GetNegStockItem(mNegStock, cmbItemCode.text) <> "" Then
                    lblstock.Caption = GetStock(cmbItemCode.text, "", mGodown, allocation.AllocationString, TxtWoNumber.text)
                    If Val(TxtQty.text) > Val(lblstock.Caption) Then
                        MsgBox "Dear " + gUser + ", Stock goes Negative(-)", vbOKOnly + vbInformation
                        If mNegStock = "R" Then Exit Sub
                    End If
                End If
            End If
        End If
    End If
    
    
    If optconsume.Value = True And Trim(txtbatch.text) <> "" Then
        If Trim(txtbatch.text) <> "" Then
            If Val(FindValue("Select IsNull(sum(Qty),0) from Stock where  Branch='" + gBranch + "' And Code='" + cmbItemCode.text + "' and Batch='" + txtbatch.text + "' and NotinStock=0 and Store='" + mGodown + "'")) < TxtQty.text Then
                MsgBox "Dear " + gUser + ", Entered qty. is greater than batch qty. Can't Accept...", vbOKOnly + vbInformation
                Exit Sub
            End If
        End If
    End If
    If mSecondUnit <> "False" Then
        If optconsume.Value = True And Trim(txtbatch.text) <> "" Then
            If Trim(txtbatch.text) <> "" Then
                If Val(FindValue("Select IsNull(sum(Qty2),0) from Stock where  Branch='" + gBranch + "' And Code='" + cmbItemCode.text + "' and Batch='" + txtbatch.text + "' and NotinStock=0 and Store='" + mGodown + "'")) < txtqty2.text Then
                    MsgBox "Dear " + gUser + ", Entered qty2. is greater than batch qty2. Can't Accept...", vbOKOnly + vbInformation
                    Exit Sub
                End If
            End If
        End If
    End If
    If Trim(txtbatch.text) = "" Then
        If gCompany = "PARIKH" Then
            MsgBox gSal + " Entry not save without Batch no.", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
'    If gCompany = "SURAJ" Then
'        If Val(TxtQty.text) > Val(FindValue("Select IsNull(Qty,0) from Workorder where Branch='" + gBranch + "' And  YearCode+Type+Prefix+Srl='" + txtprodwonumber.text + "'")) Then
'            MsgBox "Entered wastage qty. not accept greater then lot qty.", vbOKOnly + vbInformation
'            Exit Sub
'        End If
'    End If
'
    Dim mdec As Integer
    Dim mdec2 As Integer
    mdec = Val(FindValue("select NoOfDecimal from unitmaster where ShortName='" + lblunit.Caption + "'"))
    mdec2 = Val(FindValue("select NoOfDecimal from unitmaster where ShortName='" + cmbunit2.text + "'"))
    If entrymodep = "Add" Then
        gridproduct.Rows = gridproduct.Rows + 1
        mRowSel = gridproduct.Rows - 2
    End If
    
        ' Call lockcontroltagwise(FrmSubCont, True, "")
    
    CnnDatabase.BeginTrans
        'CnnDatabase.Execute "Delete from " + mTempStock + " where Sno In ('" + txtsno.text + "','1" + Right(txtsno.text, 4) + "')"
    'If (Left(txtsno.text, 1) = "0" And optmfg.Value = True) Or (Left(txtsno.text, 1) = "0" And gSubtype = "IS") Then
            rsStock.CursorLocation = adUseClient
           
            rsStock.Open "select * from " + mTempStock + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            CnnDatabase.Execute "Delete from " + mTempStock + " where Sno In ('" + txtsno.text + "')"
                With rsStock
                .AddNew
                Call NullValueChange(rsStock)
                !Yearcode = gYearcode
                !MainType = "IV"
                !SubType = gSubtype
                !Type = mtype
                !Prefix = mprefix
                !srl = msrl
                !Party = FindValue("Select Code From Master Where Name = '" + cmbParty.text + "'")
                If cmbExciseType.text = "EXCISABLE" Then
                   !Exciseas = 2
                Else
                   !Exciseas = 0
                End If
                !Branch = gBranch
                !sno = txtsno.text
                !Code = cmbItemCode.text
                !notinstock = 0
                !QcDone = 1
                !IssueNo = TxtSlipNO.text
                !BillNumber = TxtSlipNO.text
                !ChlnNumber = TxtSlipNO.text
                !CurrName = "INR"
                !CurrRate = 1
                If gSubtype = "IS" Then
                    !Qty = Round(TxtQty.text * -1, mdec)
                    !Qty2 = IIf(txtqty2.Visible = False, 0, Round(txtqty2.text * -1, mdec))
                Else
                    !Qty = Round(TxtQty.text, mdec)
                    !Qty2 = IIf(txtqty2.Visible = False, 0, Round(txtqty2.text, mdec))
                End If
                !Unit = lblunit.Caption
                !PerUnit = lblunit.Caption
                !Rate = txtrate.text
                !Amt = txtamt.text
                !UnitRate = Val(txtrate.text)
                !Shift = Val(cmbshift.text)
                !rateper = txtper.text
                !Store = IIf(mGodown <> "", mGodown, "000001")
                !Narr = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
                !zQty = Trim(Str(Val(TxtQty.text)))
                !mfgdate = datemfg.mDocDate
                !ExpDate = dateexpiry.mDocDate
                !ChlnNumber = TxtSlipNO.text
                !chlndate = DateChln.mDocDate
                !Taxable = txtamt.text
                !acceptedqty = TxtQty.text
                'If gKnack = True And mtype <> "RSC" Then
                !Pending = Val(TxtQty.text)
                'Else
                '    !Pending = 0
                'End If
                !Authorise = "A01"
                !AuthIds = gUser
                !prodate = DateDoc.mDocDate
                !HWSerial = gHWSerial
                !HWSerial2 = gHWSerial2
                !Cancelled = 0
                !FirstSNo = IIf(mRowSel = 1, 1, 0)
                !reasoncode = mreason
              '  !OrdNumber = IIf(mprodOrdNumber <> "", mprodOrdNumber, "")
                !EmpID = mLabour
                !QtyEqsn = "R"
                !OrdNumber = IIf(txtProdOrd.text <> "", txtProdOrd.text, TxtWoNumber.text)
                !Wonumber = IIf(txtprodwonumber.text <> "", txtprodwonumber.text, "")
                
                !EnteredBy = gUser
                If txtbatch.text <> "" Then !Batch = txtbatch.text
                Call allocation.SaveData(rsStock)
                .Update
            End With
    rsStock.Close
    'End If
    ' rsStock1.Close
    'End If
    Call griddataentrysetting("DataEntry - MFG Process", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and Stores.branch = '" + gBranch + "' Order By Sno ", gridproduct)
    'frameproduct.Visible = False
    gridproduct.TopRow = gridproduct.Rows - 1
    lblMfg.Caption = ":- "
    lblConsume.Caption = ":- "
    lblMfg2.Caption = "/ "
    lblConsume2.Caption = "/ "
    'lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit = 'Nos' Then Qty2 Else Qty End),0) from " + mTempStock + " where Qty>0")))
    'lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(case when Unit = 'Nos' Then Qty2 Else Qty End)),0) from " + mTempStock + " where Qty<0")))
    'lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit = 'Nos' Then Qty Else Qty2 End),0) from " + mTempStock + " where Qty>0")))
    'lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(case when Unit = 'Nos' Then Qty Else Qty2 End)),0) from " + mTempStock + " where Qty<0")))
    
    lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit='Kgs' Then Qty Else Qty2 End),0) from " + mTempStock + " where Qty>0")))
    lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(case when Unit='Kgs' Then Qty Else Qty2 End)),0) from " + mTempStock + " where Qty<0")))
    lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit='Kgs' Then Qty2 Else Qty End),0) from " + mTempStock + " where Qty>0")))
    lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Case when Unit='Kgs' then Qty2 Else Qty End)),0) from " + mTempStock + " where Qty<0")))

    cmbMachine.Enabled = False
    If optmfg.Value = True And UCase(entrymodep) = "ADD" Then
        frameproduct.Visible = True
        cmdprodadd_Click
        cmbMachine.Enabled = False
        cmbItemCode.SetFocus
    Else
        frameproduct.Visible = False
    End If
    CnnDatabase.CommitTrans
End Sub
Private Sub cmddiscard_Click()
    frameproduct.Visible = False
    Call lockcontroltagwise(FrmSubCont, True, "")
    cmdprodadd.SetFocus
End Sub

Private Sub cmdexit_Click()
    DropTable mTempItemAddon
    DropTable mTempStock
    DropTable mTempAlloc
    DropTable FrmItemAddon.mtempaddon
    Unload FrmTimeValidate
    Unload FrmItemAddon
    Unload frmmain
    Unload FrmAddon
    Unload FrmSubCont
End Sub

Private Sub cmdprodadd_Click()
    Dim mR1Code As String, mN1Code As String
'    If TxtSlipNO.text = "" Then
'        MsgBox "Dear " + gUser + ", Slip no. not entered", vbOKOnly + vbInformation
'        TxtSlipNO.SetFocus
'        Exit Sub
'    End If
    
    mR1Code = FindValue("SElect isnull(code,'') as Code from Workorder Where Branch = '" + gBranch + "' And Yearcode+Type+Prefix+Srl = '" + FrmSubCont.TxtWoNumber.text + "' ")
    'Changed On 03-05-2011
    'mN1Code = FindValue("Select isnull(F014,'') as Code from Addon@p Where Code = '" + mR1Code + "' ")
    mN1Code = FindValue("Select isnull(F014+F016+F017+F018,'') as Code from Addon@p Where Code = '" + mR1Code + "'") + mR1Code
    'Call comboboxaddfromdata(cmbitemcode, "select code from itemmaster where flag='L' and Code in ('" + mR1Code + "'," + mN1Code + ") or Code like 'SCR%' order by code", "code")
    If gKnack = True Then
        'Call comboboxaddfromdata(cmbitemcode, "select code from itemmaster where flag='L' and (Code in (Select Code From WorkOrderStk where YearCode+Type+Prefix+Srl='" + txtwonumber.text + "' And Branch='" + gBranch + "') Or Code='" + mFinishItem + "' Or Code Like '" + mFinishItem + "-PR%' Or Code Like '" + mFinishItem + "-AL%' Or Code Like '" + mFinishItem + "-EL%') Order by Name", "code")
        'Call comboboxaddfromdata(cmbitemname, "select Name from itemmaster where flag='L' and (Code in (Select Code From WorkOrderStk where YearCode+Type+Prefix+Srl='" + txtwonumber.text + "' And Branch='" + gBranch + "') Or Code='" + mFinishItem + "' Or Code Like '" + mFinishItem + "-PR%' Or Code Like '" + mFinishItem + "-AL%' Or Code Like '" + mFinishItem + "-EL%') Order by Name", "Name")
        'For IPX ENtry in MFG TYPE
        Call comboboxaddfromdata(cmbItemCode, "select code from itemmaster where flag='L' Order by Code", "code")
        Call comboboxaddfromdata(cmbitemname, "select Name from itemmaster where flag='L'  Order by Name", "Name")
    Else
        Call comboboxaddfromdata(cmbItemCode, "select code from itemmaster where flag='L' and CharIndex(Code,'" + mN1Code + "')<>0 or Code like 'SCR%' order by code", "code")
        'Call comboboxaddfromdata(cmbitemcode, "select code from itemmaster where flag='L' order by code", "code")
    End If
    
  
    cmbItemCode.Locked = False
    cmbItemCode.Enabled = True
    allocation.BlankGrid
    
    mprodOrdNumber = ""
    If cmbParty.text = "" And gCompany <> "SURAJ" And gType <> "MFG" Then
        MsgBox gUser + ", Party not selected", vbOKOnly + vbInformation
        cmbParty.SetFocus
        Exit Sub
    End If

    'If txtParentBatch.Visible = True And mAutoTransfer = False Then
    '    If gKnack = False Then
    '        If txtParentBatch.text = "" Or Val(txtParentBatch.ToolTipText) = 0 Then
    '            MsgBox "Parent Document not selected", vbOKOnly + vbInformation
     '           Exit Sub
     '       End If
     '   End If
    'End If
    
    
    Call FrmItemAddon.BlankGrid
    
    allocation.BlankGrid
    
    mQcCheck = False
    'Call lockcontroltagwise(FrmSubCont, False, "")
    TxtQty.GetData 0
    txtqty2.GetData 0
    cmbItemCode.text = ""
    cmbitemname.text = ""
    cmbunit2.text = ""
    txtbatch.text = ""
    txtSolidPercentage.text = ""
    'txtIssueNo.text = ""
    entrymodep = "Add"
    frameproduct.Top = (FrmSubCont.Height - frameproduct.Height) / 2
    frameproduct.Left = (FrmSubCont.Width - frameproduct.Width) / 2
    frameproduct.Visible = True
   ' Call txtboxtextblanktagwise(FrmSubCont, "PROD")
    txtper.text = 1
    mSno = FindValue("select isnull(max(sno),'') as sno from " + mTempStock + "")
    txtsno.text = FindSno(mSno)
    If cmbMachine.ListIndex <> -1 Then cmbprodmachine.text = cmbMachine.text
    
    Call txtper.GetData(1)
    If mQtyLock = True Then TxtQty.enableyesno False
    If gCompany <> "SURAJ" Then
        If TxtWoNumber.text <> "" Then txtprodwonumber.text = TxtWoNumber.text
    End If
    If TxtWoNumber.text <> "" Then txtProdOrd.text = TxtWoNumber.text
    If gCompany = "PARIKH" Then cmdbatch.Enabled = False
    If Val(txtsno.text) = 1 Then
        cmbItemCode.SetFocus
    Else
        'If gCompany = "SURAJ" Then
        '    optmfg.Value = True
        '    mRowSel = 1
        'End If
    End If
    'If gCompany = "KNACK" Then
'        If (gSubtype = "IS" And gType = "ISU") Or (gSubtype = "FS" And gType = "RFS") Then
'            cmbGodown.text = FindValue("Select Name From Stores Where Name = 'JOBWORK BY US STORE' And Branch ='" + gBranch + "'")
'        End If
    'End If
    
    optconsume.Value = True
End Sub
Private Sub cmdSave_Click()
    If cmdSave.Caption = "Delete" Then
        DeleteTransaction
        Exit Sub
    End If
    
    If CheckPeriodLock(mtype, DateDoc.mDate) = True Then
        DateDoc.datesetfocus
        Exit Sub
    End If
    
    If TxtSlipNO.text = "" Then
        MsgBox "Dear " + gUser + ", Slip no. not entered", vbOKOnly + vbInformation
        TxtSlipNO.SetFocus
        Exit Sub
    End If
    
    If gridproduct.Rows > 1 And gridproduct.TextMatrix(1, 1) = "" Then
        MsgBox "Dear " + gUser + ", No product detail entered", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If FrmAddon.CheckValidations() = False Then Exit Sub
    
    If gCompany = "PARIKH" Then
        Dim mNo As Integer
        mNo = Val(FindValue("Select count(*) from " + mTempStock + " where Ltrim(Rtrim(Batch))='' And Qty<0"))
        If mNo > 0 Then
            MsgBox "Batch no. not entered in sr." + CStr(mNo) + ". Can't Accept", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    If mNegStock = "R" And gCompany <> "SURAJ" Then
        Dim mAllocStr As String
        OpenRsView rsStock, mTempStock, "1=2"
        If rsStock.Fields.Count <> 0 Then
            For i = 0 To rsStock.Fields.Count - 1
                If Left(UCase(rsStock.Fields(i).Name), 1) = "X" Then mAllocStr = mAllocStr + rsStock.Fields(i).Name + ","
            Next
        End If
        rsStock.Close
        If mAllocStr <> "" Then mAllocStr = "," + Mid(mAllocStr, 1, Len(mAllocStr) - 1)
        
        OpenRsView rsStock, "", , "Select I.SecondUnit,S.Code,S.Store,sum(Abs(Qty)) as Qty,sum(Abs(Qty2)) as Qty2 " + mAllocStr + " from " + mTempStock + " s Inner join itemmaster i on s.code = i.code Where Qty<0 group by I.SecondUnit,S.Code,S.Store" + mAllocStr + " order by S.Code"
        With rsStock
            If .EOF = False Then
                .MoveFirst
                Do While .EOF = False
                    If GetNegStockItem(mNegStock, rsStock!Code) <> "" Then
                        mAllocStr = ""
                        For i = 0 To rsStock.Fields.Count - 1
                            If Left(UCase(rsStock.Fields(i).Name), 1) = "X" Then mAllocStr = mAllocStr + rsStock.Fields(i).Name + "='" + rsStock.Fields(i).Value + "' And "
                        Next
                        If mAllocStr <> "" Then mAllocStr = Mid(mAllocStr, 1, Len(mAllocStr) - 4)
                        
                        If Val(rsStock!Qty) > GetStock(!Code, "", !Store, mAllocStr, TxtWoNumber.text) Then
                            MsgBox "Dear " + gUser + ", Stock goes Negative(-) in Code " + !Code, vbOKOnly + vbInformation
                            If mNegStock = "R" Then
                                rsStock.Close
                                Exit Sub
                            End If
                        End If
                        If rsStock!Secondunit <> False Then
                            If Val(rsStock!Qty2) > GetStock2(!Code, "", !Store, mAllocStr, TxtWoNumber.text) Then
                                MsgBox "Dear " + gUser + ", Stock goes Negative(-) in 2nd Qty in Code " + !Code, vbOKOnly + vbInformation
                                If mNegStock = "R" Then
                                    rsStock.Close
                                    Exit Sub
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
    
    ' for checking adjust purchase order
    
    'Modify By Ritesh For Ordnumber checking
    Dim mORdCheck As String
    
'    If (gSubtype = "FS" And gType <> "RFS") Then
'        OpenRsView rsStock, mTempStock, " Qty>0"
'        If rsStock.EOF <> True Then
'            rsStock.MoveFirst
'            Do While rsStock.EOF <> True
'            mORdCheck = FindValue("Select Isnull(F128,'') From " + mTempItemAddon + " Where  Sno='" + rsStock!sno + "' ")
'            If (gCompany = "KNACK" And mORdCheck = "YES") Or (gCompany = "KNACK" And mORdCheck = "WASTAGE") Then
'
'            Else
'                If rsStock!OrdNumber = "" Then
'                    MsgBox "Order number not adjusted in sno no. " + rsStock!sno + ", Can't Accept...", vbOKOnly + vbInformation
'                    rsStock.Close
'                    Exit Sub
'                End If
'            End If
'                rsStock.MoveNext
'            Loop
'       End If
'        rsStock.Close
'    ElseIf (gSubtype = "IS" And gType = "ISU") Then
'        OpenRsView rsStock, mTempStock, " Qty<0"
'        If rsStock.EOF <> True Then
'            rsStock.MoveFirst
'            Do While rsStock.EOF <> True
'            mORdCheck = FindValue("Select Isnull(F128,'') From " + mTempItemAddon + " Where  Sno='" + rsStock!sno + "' ")
'            If (gCompany = "KNACK" And mORdCheck = "YES") Or (gCompany = "KNACK" And mORdCheck = "WASTAGE") Then
'
'            Else
'                If rsStock!OrdNumber = "" Then
'                    MsgBox "Order number not adjusted in sno no. " + rsStock!sno + ", Can't Accept...", vbOKOnly + vbInformation
'                    rsStock.Close
'                    Exit Sub
'                End If
'            End If
'                rsStock.MoveNext
'            Loop
'       End If
'        rsStock.Close
'    End If
    
    'If gSubtype = "IS" And gType = "ISU" Then
    '    Dim rsStk As Recordset
    '    OpenRsView rsStock, mTempStock, " Qty>0"
    '    If rsStock.EOF <> True Then
    '        rsStock.MoveFirst
    '        Do While rsStock.EOF <> True
    '            If rsStock!Narr = "" Then
    '                MsgBox "Challan number not adjusted in sno no. " + rsStock!sno + ", Can't Accept...", vbOKOnly + vbInformation
    '                rsStock.Close
    '                Exit Sub
    '            End If
    '            rsStock.MoveNext
    '        Loop
    '   End If
    '    rsStock.Close
    'End If
    
    If cmbExciseType.text = "" Then
        MsgBox "Excise Not Selected.", vbOKOnly + vbInformation
    End If
    
    Dim a As Integer
    a = 1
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
    'added for temparary..on 01 may 2012
    
'    If gSubtype = "FS" And gCompany <> "KNACK" Then
'        If gCompany = "KNACK" And gSubtype = "FS" And gType = "RSC" Then
'            If Val(FindValue("Select Abs(sum(case when Unit='Kgs' Then Qty Else Qty2 End)) from " + mTempStock + " where Qty<0")) <> Val(FindValue("Select Abs(sum(case when Unit='Kgs' Then Qty Else Qty2 End)) from " + mTempStock + " where Qty>0")) Then
'                MsgBox gUser + ", Mfg & Consume qty. not match. Can't Accept", vbOKOnly + vbInformation
'                Exit Sub
'            End If
'        ElseIf gCompany = "PARIKH" And mInkType = True And UCase(mtype) = "MIC" And gKnack = False Then
'            If Val(FindValue("Select Abs(sum(Qty)) from " + mTempStock + " where Qty>0")) <> Val(FindValue("Select Abs(sum(Qty)) from " + mTempStock + " where Qty>0")) <> 0 Then
'                MsgBox gUser + ", Mfg Entry not allowed in this type. Can't Accept", vbOKOnly + vbInformation
'                Exit Sub
'            End If
'        End If
'    End If
'
    
    'TfatMFgRatio.Inf
    'If Dir(App.Path + "\TfatMfgRatio.inf") <> "" Then
    '    If CheckMfgRatio() = False Then Exit Sub
    'End If
    
    
    If UCase(EntryMode) = "ADD" Then
        mYearCode = gYearcode
        mprefix = getprefix("M", DateDoc.mDocDate)
        txtsrl.text = FindDocno("Select isnull(max(srl),'') as srl from stock where Branch = '" + gBranch + "' And yearcode='" + mYearCode + "' and type='" + mtype + "'")
        msrl = txtsrl.text
    Else
        msrl = txtsrl.text
    End If
    SaveData
    TxtWoNumber.Locked = False
End Sub
Private Sub datedoc_nextsetfocus()
    DateDoc.GetmDate
    If CheckPeriodLock(mtype, Format(DateDoc.mDate, "dd-mmm-yyyy")) = True Then
        DateDoc.datesetfocus
        cmdprodadd.Enabled = False
        cmbParty.Enabled = False
        TxtWoNumber.Enabled = False
        cmdSave.Enabled = False
        Exit Sub
    End If
     If Format(DateDoc.mDate, "dd-mmm-yyyy") < Format(Now, "dd-mmm-yyyy") Then
        If CheckBackDateLock(mtype, Format(DateDoc.mDate, "dd-mmm-yyyy")) = True Then
            DateDoc.datesetfocus
            cmdprodadd.Enabled = False
            cmbParty.Enabled = False
            TxtWoNumber.Enabled = False
            cmdSave.Enabled = False
            Exit Sub
        End If
    End If
    cmdprodadd.Enabled = True
    cmbParty.Enabled = True
    TxtWoNumber.Enabled = True
    cmdSave.Enabled = True
   ' If cmbProcess.Enabled = True Then cmbProcess.SetFocus
End Sub
Private Sub txtnarr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdAddon.SetFocus
End Sub
Private Sub txtper_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmbprodprocess.SetFocus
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
    mTouchdate = rsStock.Fields("touchdate")
    rsStock.Close
    
    Dim mDate As String
    mDate = Format(DateDoc.mDocDate, "mm/dd/yyyy")
    
    msqlstr = ""
    
    If gCompany = "PARIKH" Or gCompany = "KNACK" Or gCompany = "SURAJ" Then
        msqlstr = "update " + mTempStock + " set srl='" + msrl + "',prefix='" + mprefix + "',docdate='" + mDate + "',touchvalue=" + Trim(Str(mTouchValue)) + ",authids='" + gUser + "',billdate='" + mDate + "',mcserial='" + msrl + "',Machine=(Case when Ltrim(Rtrim(Machine))='' then '" + cmbMachine.text + "' else Machine end),MfgDate='" + MMddYY(FrmTimeValidate.txtDateFrom.mDocDate) + " " + Format(FrmTimeValidate.txtStartTime.Value, "hh:mm:ss") + "',ordDate='" + MMddYY(FrmTimeValidate.txtDateTo.mDocDate) + " " + Format(FrmTimeValidate.txtEndTime.Value, "hh:mm:ss") + "'"
    Else
        msqlstr = "update " + mTempStock + " set srl='" + msrl + "',prefix='" + mprefix + "',docdate='" + mDate + "',orddate='" + mDate + "',touchvalue=" + Trim(Str(mTouchValue)) + ",authids='" + gUser + "',billdate='" + mDate + "',shift=" + cmbshift.text + ",mcserial='" + msrl + "',Pending=Qty2," & _
                  "batch=(case when rtrim(ltrim(batch))='' and Qty>0 then  '" + mYearCode + mtype + "sno" + msrl + "' else batch end)"
    End If
    
    CnnDatabase.Execute msqlstr
    CnnDatabase.Execute "update " + mTempStock + " set firstsno=1 where sno=(select top 1 sno from " + mTempStock + " as a order by sno)"
    
    CnnDatabase.Execute "update " + mTempStock + " set billnumber='" + TxtSlipNO.text + "',issueno= '" + TxtSlipNO.text + "'"
    'If gCompany = "PARIKH" Then
    'Modify on 15-Aug for knack packaging
    
    If gCompany = "PARIKH" Or gCompany = "KNACK" Then
        'Batch No.Update
          If Dir(App.Path + "\AutoBarCode.Inf") <> "" Then
                'mBatch = Trim(Str(Val(FindValue("select IsNull(MAX(CAST(Batch AS Int)),0) as Batch from stock where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and Qty>0 and SubType in ('IC','MP')")) + 1))
                mBatch = Trim(Str(Val(FindValue("Select IsNull(MAX(CAST(Batch AS Int)),0) as Batch from Stock where branch='" + gBranch + "' and Qty>0 and notinstock = 0 ")) + 1))
                'If mBatch = "" Then mBatch = Trim(Str(Val(FindValue("select IsNull(MAX(CAST(Batch AS Int)),0) as Batch from stock where branch='" + gBranch + "' and Qty>0 and SubType in ('IC','MP')")) + 1))
                Dim mpending As String, mIssue As String, ccode As String
                Dim r As String, rs As New ADODB.Recordset, mRs1 As New ADODB.Recordset
            
            'If gSubtype = "IS" Then
             '
              '  OpenRsChange rs, mTempStock, "Qty<0"
              '  OpenRsChange mRs1, mTempStock, "Qty>0"
              '   If rs.EOF = False Then
              '      rs.MoveFirst
              '      Do While rs.EOF = False
              '          'Dim mPending As String, mIssue As String, ccode As String
               '         mPending = Val(rs!Qty * -1)
              '          mIssue = rs!Narr
              '          ccode = rs!Code
              '          If gSubtype = "IS" Then
                '            CnnDatabase.Execute "Update Stock Set Pending = Pending - cast('" + mPending + "' as Float)  Where Yearcode+Type+Prefix+Sno+Srl = '" + mIssue + "' And Code = '" + ccode + "' and Qty>0 ", adOpenDynamic, adLockReadOnly
                '        End If
                '        rs.MoveNext
                '    Loop
                ''End If
                'rs.Close
                
            
            If mBatch = "" Then mBatch = Trim(Str(Val(FindValue("select IsNull(MAX(CAST(Batch AS Int)),0) as Batch from stock where branch='" + gBranch + "' and Qty>0 and NotinStock = 0 ")) + 1))
            OpenRsChange rsStock, mTempStock, "Qty>0 and WasteFlag<>'W'"
            If rsStock.EOF = False Then
            Dim Abatch As String
                rsStock.MoveFirst
                Do While rsStock.EOF = False
                Abatch = rsStock!Batch
                If Abatch = "" Then
                    rsStock!Batch = mBatch
                Else
                    rsStock.Update
                    rsStock.MoveNext
                    mBatch = Trim(Str(Val(mBatch) + 1))
                End If
                Loop
            End If
            rsStock.Close
        End If
    End If
    
    
            
    
    CnnDatabase.BeginTrans
    
    If UCase(gEntrymode) <> "ADD" Then
        DeleteData "Stock", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "StockExcise", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "StockQc", "", " Branch='" + gBranch + "' And  yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "Addon@D", "", " Branch='" + gBranch + "' And  yearcode='" + gYearcode + "' And Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "HPCRLabour", "", " Branch='" + gBranch + "' And  yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "AddonFS", "", " Branch='" + gBranch + "' And  yearcode='" + gYearcode + "' And Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "AddonIS", "", " Branch='" + gBranch + "' And  yearcode='" + gYearcode + "' And Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    End If
    
    'Stock Table Posting
    CnnDatabase.Execute "insert into stock select * from " + mTempStock
            'Modify BY RItesh on 10-Jun-2012 for Jobwork Pending Update
            '*************  Add by Pankaj on 18-5-12 for Job Rec Pending upadate ***********
            If gSubtype = "FS" Then
                OpenRsChange rs, mTempStock, "Qty>0 Group BY Cast(Narr as Varchar(33)),Code", "", "isnull(Sum(Abs(Qty)),0) as Qty,Cast(Narr as Varchar(33)) as Narr,Code"
                'OpenRsChange rs, mTempStock, "Qty<0"
                'OpenRsChange mRs1, mTempStock, "Qty>0"
                 If rs.EOF = False Then
                    rs.MoveFirst
                    Do While rs.EOF = False
                        Dim mPend As String, mIss As String, mCode As String, mRec As New ADODB.Recordset
                        mPend = Val(rs!Qty)
                        mIss = rs!Narr
'                        msqlstr = "Select isnull(Sum(abs(Qty)),0) as Qty From Stock Where Branch='" + gBranch + "' And Cast(Narr as Varchar(33)) = '" + mIss + "' And Qty<0 and subtype='FS'"
'                        mRec.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
'                        'Dim mpending As String
'                        mpending = Val(mRec!Qty)
                       ' mRec.Close
                        mCode = rs!Code
                        If gSubtype = "FS" Then
                            CnnDatabase.Execute "Update Stock Set Pending = abs(Qty) - cast(abs('" + mPend + "') as Float)  Where Branch='" + gBranch + "' And Yearcode+Type+Prefix+Sno+Srl = '" + mIss + "'  and Qty<0 ", adOpenDynamic, adLockReadOnly
                        End If
                        rs.MoveNext
                    Loop
                End If
                rs.Close
             '*************
           ElseIf gSubtype = "IS" And gType = "ISU" Then
                OpenRsChange rs, mTempStock, "Qty<0 Group BY Cast(Narr as Varchar(33)),Code", "", "isnull(Sum(Abs(Qty)),0) as Qty,Cast(Narr as Varchar(33)) as Narr,Code"
                'OpenRsChange rs, mTempStock, "Qty<0"
                OpenRsChange mRs1, mTempStock, "Qty<0"
                 If rs.EOF = False Then
                 
                    rs.MoveFirst
                    Do While rs.EOF = False
                        Dim mPend1 As String, mIss1 As String, mCode1 As String, mRec1 As New ADODB.Recordset
                        mPend1 = Val(rs!Qty)
                        mIss1 = rs!Narr
                        msqlstr = "Select isnull(Sum(abs(Qty)),0) as Qty From Stock Where Branch='" + gBranch + "' and Cast(Narr as Varchar(33)) = '" + mIss1 + "' And Qty>0 and type='ISU'"
                        mRec1.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
                        Dim mpending1 As String
                        mpending1 = Val(mRec1!Qty)
                        mRec1.Close
                        mCode1 = rs!Code
                        If gType = "ISU" Then
                            CnnDatabase.Execute "Update Stock Set Pending = Qty - cast('" + mpending1 + "' as Float)  Where Branch='" + gBranch + "' And Yearcode+Type+Prefix+Sno+Srl = '" + mIss1 + "'  and Qty>0 ", adOpenDynamic, adLockReadOnly
                        End If
                        rs.MoveNext
                    Loop
                End If
                rs.Close
           
           ' Else
                'Dim r As String, rs As New ADODB.Recordset, mRs1 As New ADODB.Recordset
           '     OpenRsChange rs, mTempStock, "Qty<0"
            '    OpenRsChange mRs1, mTempStock, "Qty>0"
             '    If rs.EOF = False Then
              '      rs.MoveFirst
               ''     Do While rs.EOF = False
                '        mPending = Val(rs!Qty * -1)
                '        mIssue = rs!Narr
                 '       ccode = rs!Code
                 '       If gSubtype = "IS" Then
                 '           CnnDatabase.Execute "Update Stock Set Pending = Pending - cast('" + mPending + "' as Float)  Where Yearcode+Type+Prefix+Sno+Srl = '" + mIssue + "' And Code = '" + ccode + "' and Qty>0 ", adOpenDynamic, adLockReadOnly
                  '      End If
                 '       rs.MoveNext
                 '   Loop
                'End If
                'rs.Close
            End If
        
    'Dim tQty As String
    'tQty = Val(txtqty.text)
    'HPCRLabour
    Dim rslabour As New ADODB.Recordset
    Dim rsqc As New ADODB.Recordset
    
    OpenRsAdd rsqc, "stockqc", ""
    OpenRsAdd rslabour, "HPCRLabour", ""
    OpenRsView rsStock, mTempStock, ""
    Dim rsExcise As New ADODB.Recordset
    OpenRsAdd rsExcise, "stockexcise", ""
        
    If rsStock.EOF = False Then
        rsStock.MoveFirst
        Do Until rsStock.EOF
            rslabour.AddNew
            Call NullValueChange(rslabour)
            rslabour!Branch = rsStock!Branch
            rslabour!Shift = rsStock!Shift
            rslabour!EmpID = rsStock!EmpID
            rslabour!Machine = rsStock!Machine
            rslabour!Authorise = rsStock!Authorise
            rslabour!TouchValue = rsStock!TouchValue
            rslabour!Docdate = rsStock!Docdate
            rslabour!Desgn = ""
            rslabour!Rate = rsStock!Rate
            rslabour!AuthIds = rsStock!AuthIds
            rslabour!Mould = ""
            rslabour!Code = rsStock!Code
            rslabour!Yearcode = rsStock!Yearcode
            rslabour!HWSerial = rsStock!HWSerial
            rslabour!srl = rsStock!srl
            rslabour!Type = rsStock!Type
            rslabour!Prefix = rsStock!Prefix
            rslabour!SrlInStock = ""
            rslabour!Qty = rsStock!Qty
            rslabour!sno = rsStock!sno
            rslabour!Store = rsStock!Store
            rslabour!HWSerial2 = rsStock!HWSerial2
            'rslabour!HoursWorked = .Fields("hoursworked")
            rslabour!MCSerial = rsStock!MCSerial
            rslabour!FirstSNo = rsStock!FirstSNo
            rslabour!ProcessCode = rsStock!ProcessCode
            rslabour!QtyEqsn = rsStock!QtyEqsn
            rslabour!EnteredBy = rsStock!EnteredBy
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
            'QcData
            If rsStock!QcRequire = True And rsStock!Qty > 0 Then
                rsqc.AddNew
                Call NullValueChange(rsqc)
                rsqc!qtysno = 1
                rsqc!Yearcode = rsStock!Yearcode
                rsqc!sno = rsStock!sno
                rsqc!Docdate = rsStock!Docdate
                rsqc!Qty = rsStock!Qty
                rsqc!qtytype = "A"
                rsqc!Store = ""
                rsqc!SubType = rsStock!SubType
                rsqc!Prefix = rsStock!Prefix
                rsqc!Branch = rsStock!Branch
                rsqc!Qty2 = rsStock!Qty2
                rsqc!reason = rsStock!reason
                'rsqc!authorised = rsstock!authorised
                rsqc!selfcertified = 0
                rsqc!srl = rsStock!srl
                rsqc!Type = rsStock!Type
                rsqc!Code = rsStock!Code
                rsqc!MainType = rsStock!MainType
                rsqc!TouchValue = rsStock!TouchValue
                rsqc!AuthIds = rsStock!AuthIds
                rsqc!qcnarr = ""
                rsqc!HWSerial = rsStock!HWSerial
                rsqc!HWSerial2 = rsStock!HWSerial2
                rsqc!Wonumber = rsStock!Wonumber
                rsqc!factor = rsStock!factor
                For i = 0 To rsqc.Fields.Count - 1
                    If Mid(rsqc.Fields(i), 1, 1) = "X" Then rsqc.Fields(i) = rsStock.Fields(rsqc.Fields(i))
                Next
                rsqc!FirstSNo = rsStock!FirstSNo
                rsqc!QtyEqsn = rsStock!QtyEqsn
                rsqc!Unit = rsStock!Unit
                rsqc!Unit2 = rsStock!Unit2
                rsqc!Batch = rsStock!Batch
                rsqc!EnteredBy = rsStock!EnteredBy
                rsqc.Update
            End If
            
        If cmbExciseType.text = "EXCISABLE" Then
           With rsExcise
                .AddNew
                'NullValueCheck rsExcise
                Call NullValueChange(rsExcise)
                .Fields("YearCode") = rsStock.Fields("YearCode")
                .Fields("Branch") = rsStock.Fields("Branch")
                .Fields("Type") = rsStock.Fields("Type")
                .Fields("Prefix") = rsStock.Fields("Prefix")
                .Fields("Srl") = rsStock.Fields("Srl")
                .Fields("Sno") = rsStock.Fields("Sno")
                .Fields("Code") = rsStock.Fields("Code")
                .Fields("Qty") = rsStock.Fields("Qty")
                .Fields("AssRate") = rsStock.Fields("Rate")
                .Fields("AssAmt") = rsStock.Fields("amt")
                '.Fields("ExcRate") = Val(txtexcrate.text)
                '.Fields("ExcAmt") = Round(rssales.Fields("amt") * Val(txtexcrate.text) / 100, 2)
                .Fields("ExcInvNo") = TxtSlipNO.text
                '.Fields("TotExcAmt") = Val(txtexcise.text)
                '.Fields("TotExcRate") = Val(txtexcrate.text)
                '.Fields("TotAssAmt") = Val(txtassessable.text)
                 Dim xexciseas As String
                 If FrmSubCont.cmbExciseType.text = "EXCISABLE" Then
                      xexciseas = 2
                 Else
                      xexciseas = 0
                 End If
                '.Fields("CessAmt") = Round(!ExcAmt * Val(txtexcrate.text) / 100, 2)
                '.Fields("SHECessAmt") = Round(!ExcAmt * Val(txtshsrate.text) / 100, 2)
                .Fields("ExciseAs") = xexciseas
                .Fields("MainType") = rsStock.Fields("MainType")
                .Fields("SubType") = rsStock.Fields("SubType")
                .Fields("DocDate") = rsStock.Fields("DocDate")
                '.Fields("Excise000009993") = Val(txtexcise.text)
                .Fields("Excise000100000") = 0
                .Fields("Excise000009987") = 0
                '.Fields("Excise000009998") = Val(txtexcise.text)
                .Fields("Excise000009995") = 0
                .Fields("Excise000009999") = 0
                '.Fields("ECCode") = mexciseas
                '.Fields("ExciseRebate") = IIf(chkclaim.Value = 1, 1, 0)
                .Fields("IsNotExcise") = 0
                Dim mtariff As String
                mtariff = FindValue("select tariff from itemmaster where code='" + rsStock.Fields("code") + "'")
                .Fields("Tariff") = IIf(mtariff <> "", mtariff, "")
                .Fields("TouchValue") = rsStock.Fields("TouchValue")
                .Fields("Authorise") = rsStock.Fields("Authorise")
                .Fields("AuthIds") = rsStock.Fields("AuthIds")
                .Fields("Qty2") = rsStock.Fields("Qty2")
                .Fields("Unit2") = rsStock.Fields("Unit2")
                .Fields("Unit") = rsStock.Fields("Unit")
                .Fields("Rate") = rsStock.Fields("Rate")
                .Fields("HWSerial") = rsStock.Fields("HWSerial")
                .Fields("ExcDate") = DateChln.mDocDate
                .Fields("TotQty") = Val(lblMfg.Caption)
                '.Fields("ExciseReason") = IIf(txtreason.text <> "", txtreason.text, "")
                '.Fields("ReasonType") = cmbreason.ListIndex
                .Fields("ExcUnits") = ""
                .Fields("RateType") = 0
                .Fields("AmoRate") = 0
                .Fields("cRate") = 0
                '.Fields("Cess") = Val(txtcessrate.text)
                '.Fields("TotCessAmt") = Val(txtcess.text)
                '.Fields("TotCess") = Val(txtcessrate.text)
                '.Fields("BEDAmt") = Val(txtexcise.text)
                '.Fields("TotBEDAmt") = Val(txtexcise.text)
                .Fields("Excise000009986") = 0
                .Fields("Excise000100006") = 0
                .Fields("MRPRate") = 0
                .Fields("AbtRate") = 0
                .Fields("FirstSno") = rsStock.Fields("FirstSno")
                .Fields("AssRateOrg") = 0
                .Fields("QtyEqsn") = ""
                .Fields("Excise000009985") = 0
                .Fields("Excise000100007") = 0
                .Fields("HWSERIAL2") = rsStock.Fields("HWSERIAL2")
                .Fields("Excise000009983") = 0
                .Fields("Excise000009984") = 0
                '.Fields("SHECess") = Val(txtshsrate.text)
                '.Fields("TotSHECess") = Val(txtshsrate.text)
                '.Fields("TotSHECessAmt") = Val(txtshscess.text)
                .Fields("ADC") = 0
                .Fields("ADCAmt") = 0
                .Fields("Excise000100010") = 0
                .Fields("TotADC") = 0
                .Fields("TotADCAmt") = 0
                .Fields("Excise000009988") = 0
                .Fields("EnteredBy") = rsStock.Fields("EnteredBy")
                .Fields("Excise000009971") = 0
                .Fields("Excise000009972") = 0
                .Fields("Excise000009973") = 0
                .Fields("Excise000009974") = 0
                .Fields("Excise000009975") = 0
                .Fields("Excise000009978") = 0
                .Fields("Excise000009979") = 0
                .Fields("Excise000100011") = 0
                '.Fields("Excise000100012") = Val(txtshscess.text)
                '.Fields("Excise000100013") = Val(txtcess.text)
                .Update
           End With
        End If
        rsStock.MoveNext
        Loop
    End If
    rsExcise.Close
    rsStock.Close
    rslabour.Close
    rsqc.Close
    'If cmbExcise.text = "Entry" Then
       'StockExcise
       Dim mQty As Currency, mqty2 As Currency
       mQty = Val(lblMfg.Caption)
       'mqty2 = Val(lblMfg2.Caption)
      'Call excise.SaveData(gYearcode, "IV", gSubtype, mtype, mprefix, msrl, Trim(Str(mTouchValue)), Trim(Str(mQty)), Trim(Str(mqty2)), TxtSlipNO.text, mTempStock, 2)
    'End If
        'If mLastCycle = True And mWoParent <> "" Then
    '28-12-2009 commented below cond. Now, this condition consider in Goods Transfer Note
    'now multiple cycle start after in STD-> Transfer from Pickling To Coating
    '    multiple cycle start after in SPD-> Transfer from LG30/75 To Degressing Pickle
    'If gCompany = "SURAJ" And mWoParent <> "" And mdefgodowncode = FindValue("Select IsNull(F024,'') from addonwo where YearCode+Type+Prefix+Srl='" + mWoParent + "'") Then
    '    CnnDatabase.Execute "Update AddonWO Set F022=" + Trim(Str(mCurrCycle + 1)) + ",F023='Y' where YearCode+Type+Prefix+Srl='" + mWoParent + "'"
    'End If
    
    'Addon Update
    'Call Addon.SaveData(gYearcode, "IM", "MP", mType, mprefix, msrl, Trim(Str(mTouchValue)), datedoc.mDocDate)
    Me.MousePointer = vbDefault
    
    'AuditTrail
    OpenRsAdd rsStock, "", "select * from " + gnTfatSet + ".dbo.AuditTrail where 1=2"
    With rsStock
        .AddNew
        NullValueChange rsStock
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
        !Opmode = Mid(EntryMode, 1, 1)
        '!party = mPartyCode
        !OptionName = lblheading.Caption
        !WorkStation = "MFGENTRY"
        !Authorise = "A00"
        !AuthIds = gUser
        !HWSerial = gHWSerial
        .Update
        .Close
    End With
    
    Dim mUpdate As New ADODB.Recordset
'    If Len(mOrdNumber) > 5 Then
'    If UCase(gEntrymode) = "ADD" Then
'        OpenRsChange mUpdate, "Stock", "OrdNumber IN  (" + mOrdNumber + ")  and SubType = '" + gSubtype + "' Group By OrdNumber ", "", "isnull(Sum(Abs(Qty)),0) as Qty,OrdNumber"
'    ElseIf Len(mOrdNumber) > 16 And UCase(gEntrymode) = "EDIT" Then
'        OpenRsChange mUpdate, "Stock", "OrdNumber IN  (" + mOrdNumber + ")  and SubType = '" + gSubtype + "' Group By OrdNumber ", "", "isnull(Sum(Abs(Qty)),0) as Qty,OrdNumber"
'    Else
'        OpenRsChange mUpdate, "Stock", "OrdNumber IN  ('" + mOrdNumber + "')  and SubType = '" + gSubtype + "' Group By OrdNumber ", "", "isnull(Sum(Abs(Qty)),0) as Qty,OrdNumber"
'    End If
'    If mUpdate.EOF = False Then
'        mUpdate.MoveFirst
'        Do While mUpdate.EOF <> True
'            Dim Oqty As String
'            Oqty = Val(mUpdate!Qty)
'            CnnDatabase.Execute "Update OrdersStk Set Pending = Qty - " + Oqty + " Where Branch='" + gBranch + "' and Yearcode+Type+PRefix+Sno+srl = '" + mUpdate!OrdNumber + "' "
'            mUpdate.MoveNext
'        Loop
'    End If
'    mUpdate.Close
'    End If
'
   msqlstr = "update " + mTempItemAddon + " set  Type = '" + mtype + "' , srl='" + msrl + "',prefix='" + mprefix + "',docdate='" + mDate + "',touchvalue=" + Trim(Str(mTouchValue)) + ",authids='" + gUser + "'"
   
   
   CnnDatabase.Execute msqlstr
   
   FrmItemAddon.SaveData gYearcode, "IV", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    
   FrmAddon.SaveData gYearcode, "IV", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
   
    
'Auto GRN update
'   If gType = "RSJ" Then
'        Dim mPCode, mCrperiod As String
'        If UCase(gEntrymode) <> "ADD" Then
'            DeleteData "Stock", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='ICJ' and prefix='" + mprefix + "' and srl='" + msrl + "'"
'            DeleteData "Purchase", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='ICJ' and prefix='" + mprefix + "' and srl='" + msrl + "'"
'            DeleteData "AddonIC", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='ICJ' and prefix='" + mprefix + "' and srl='" + msrl + "'"
'            DeleteData "Addon@D", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='ICJ' and prefix='" + mprefix + "' and srl='" + msrl + "'"
'        End If
'        mPCode = FindValue("Select code from master Where name ='" + cmbParty.text + "'")
'        mCrperiod = FindValue("Select CrPeriod from Address Where name ='" + cmbParty.text + "' And SNo ='0'")
'        'mQty = FindValue("Select Sum(Qty) from " + mTempStock + " Where Qty>0 And Ordnumber<>''")
'        'mqty2 = FindValue("Select Sum(Qty2) from " + mTempStock + " Where Qty>0  And Ordnumber<>''")
'        mTouchValue = GetTouchValue
'
'        Dim mrsqty As New ADODB.Recordset
'        mrsqty.Open "Select * from " + mTempStock + " Where Qty>0 And Ordnumber<>''", CnnDatabase, adOpenStatic, adLockReadOnly
'        If mrsqty.EOF <> True Then
'            mrsqty.MoveFirst
'            Do While mrsqty.EOF <> True
'                mQty = Val(mQty) + Val(mrsqty!Qty)
'                mqty2 = Val(mqty2) + Val(mrsqty!qty2)
'                mrsqty.MoveNext
'            Loop
'            mrsqty.Close
'        End If
'
'        If mQty <> 0 Then
'            Dim mRate As Double, mAmt As Double
'            Dim rsStock1 As New ADODB.Recordset
'            rsStock1.Open "Select * from " + mTempStock + " Where Qty>0 And OrdNumber<>''", CnnDatabase, adOpenDynamic, adLockReadOnly
'            rsStock.Open "Select * from Stock Where 1 = 2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
'              With rsStock
'              rsStock1.MoveFirst
'              Do While rsStock1.EOF <> True
'                     .AddNew
'                     Call NullValueChange(rsStock)
'                     !Code = rsStock1!Code
'                     !Exciseas = 0
'                     !Yearcode = rsStock1!Yearcode
'                     !MainType = "PR"
'                     !SubType = "IC"
'                     !Type = "ICJ"
'                     !Prefix = rsStock1!Prefix
'                     !srl = rsStock1!srl
'                     !Docdate = Format(DateDoc.mDocDate, "dd/mm/yyyy")
'                     !sno = rsStock1!sno
'                     mRate = FindValue("Select Rate From Ordersstk Where Yearcode+Type+Prefix+Sno+Srl='" + rsStock1!OrdNumber + "' And Branch ='" + gBranch + "'")
'                     !Rate = mRate
'                     !NewRate = mRate
'                     !NewRateEntry = mRate
'                     !UnitRate = mRate
'                     !Branch = rsStock1!Branch
'                     !xcolor = rsStock1!xcolor
'                     !xGrade = rsStock1!xGrade
'                     !xDenier = rsStock1!xDenier
'                     !Xthickness = rsStock1!Xthickness
'                     !xWidth = rsStock1!xWidth
'                     !xLength = rsStock1!xLength
'                     !xguage = rsStock1!xguage
'                     !Party = FindValue("Select Code From Master Where Name = '" + cmbParty.text + "'")
'                     !Unit = FindValue("Select Unit From Itemmaster Where Code ='" + rsStock1!Code + "'")
'                     !QcDone = 1
'                     !Narr = rsStock1!Narr
'                     !CurrName = "INR"
'                     !CurrRate = 1
'                     !ActualQty = Val(rsStock1!Qty)
'                     !invoiceQty = Val(rsStock1!Qty)
'                     !Qty = Val(rsStock1!Qty)
'                     !qty2 = Val(rsStock1!qty2)
'                     !PerUnit = lblunit.Caption
'                     !Amt = Val(Val(!Qty) * Val(!Rate))
'                     !Shift = Val(cmbshift.text)
'                     !rateper = txtper.text
'                     !Store = rsStock1!Store
'                     !zQty = Trim(Str(Val(rsStock1!Qty)))
'                     !mfgdate = datemfg.mDocDate
'                     !ExpDate = dateexpiry.mDocDate
'                     !chlndate = DateChln.mDocDate
'                     !Taxable = Val(Val(!Qty) * Val(!Rate))
'                     !acceptedqty = rsStock1!Qty
'                     !Pending = rsStock1!Qty
'                     !Authorise = "A01"
'                     !AuthIds = gUser
'                     !HWSerial = gHWSerial
'                     !HWSerial2 = gHWSerial2
'                     !Cancelled = 0
'                     !FirstSNo = IIf(mRowSel = 1, 1, 0)
'                     !BillNumber = TxtSlipNO.text
'                     !EnteredBy = gUser
'                     !Batch = rsStock1!Batch
'                     !OrdNumber = rsStock1!OrdNumber
'                     !notinstock = 1
'                     !TouchValue = rsStock1!TouchValue
'                     rsStock1.MoveNext
'                   .Update
'                   Loop
'                End With
'         rsStock1.Close
'         rsStock.Close
'        Dim mRateTotal As Double
'
'        mAmt = FindValue("Select Sum(Amt) from Stock Where Branch ='" + gBranch + "' And Yearcode='" + gYearcode + "' And Type='ICJ' And Prefix ='" + gPrefix + "' And Srl ='" + msrl + "'")
'
'        msqlstr = "Insert into purchase"
'        msqlstr = msqlstr + " (AddTax2,CurrName,CurrRate,MainType,SubType,Type,Prefix,Srl,Amt,Amt1,TaxCode,Val1,TaxAmt,Taxable,Cess,SurCharge,RoundOff,Code,DocDate,"
'        msqlstr = msqlstr + "  BillNumber,BillDate,Qty,Branch,AddTax,zQty,CrPeriod,ChlnDate,AltAddress,DelyAltAdd,TouchValue,Authorise,AuthIds,YearCode,DelyCode,aSurcharge,HWSerial,ExcAmt,Qty2,Cancelled,CessAmt,HWSERIAL2,EnteredBy,VAL2,VAL3,VAL4,VAL5,VAL6) values"
'        msqlstr = msqlstr + " (0,'INR',      1,     'PR',  'IC',  'ICJ','" + mprefix + "','" + msrl + "'," & mAmt & "," & mAmt & ",'NO',0,0,0,0,0,0,'" + mPCode + "','" + Format(DateDoc.mDocDate, "dd-mmm-yyyy") + "',"
'        msqlstr = msqlstr + "'" + TxtSlipNO.text + "','" + Format(DateChln.mDocDate, "dd-mmm-yyyy") + "'," + Trim(Str(mQty)) + ",'" + gBranch + "',0,'" + Trim(Str(mQty)) + "'," + Trim(Str(Val(mCrperiod))) + ",'" + Format(DateDoc.mDocDate, "dd-mmm-yyyy") + "',0,0," + Trim(Str(mTouchValue)) + ",'A00','" + gUser + "','" + gYearcode + "' ,'" + mPCode + "',     0,   '" + gHWSerial + "',0," + Trim(Str(mqty2)) + ",  0,0,'" + gHWSerial2 + "', '" + gUser + "',0,0,0,0,0)"
'
'        CnnDatabase.Execute msqlstr
'
'        Call nullvalueupdloop("Select * from purchase where Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='ICJ' and prefix='" + mprefix + "' and srl='" + msrl + "'")
'       End If
'    End If
'
'    ' Auto SAles Challan Entry Pankaj 28-10-12
'
'   If gType = "ISU" Then
'        Dim nPCode, nCrperiod As String
'        If UCase(gEntrymode) <> "ADD" Then
'            DeleteData "Stock", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='OCJ' and prefix='" + mprefix + "' and srl='" + msrl + "'"
'            DeleteData "Sales", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='OCJ' and prefix='" + mprefix + "' and srl='" + msrl + "'"
'        End If
'        nPCode = FindValue("Select code from master Where name ='" + cmbParty.text + "'")
'        nCrperiod = FindValue("Select CrPeriod from Address Where name ='" + cmbParty.text + "' And SNo ='0'")
'        'mQty = FindValue("Select Sum(Qty) from " + mTempStock + " Where Qty>0 And Ordnumber<>''")
'        'mqty2 = FindValue("Select Sum(Qty2) from " + mTempStock + " Where Qty>0  And Ordnumber<>''")
'        mTouchValue = GetTouchValue
'
'        Dim mrsqty1 As New ADODB.Recordset
'        mrsqty1.Open "Select * from " + mTempStock + " Where Qty<0 And Ordnumber<>''", CnnDatabase, adOpenStatic, adLockReadOnly
'        On Error Resume Next
'        mrsqty1.MoveFirst
'        If mrsqty1.EOF <> True Then
'            Do While mrsqty1.EOF <> True
'                mQty = Val(mQty) + Val(mrsqty1!Qty)
'                mqty2 = Val(mqty2) + Val(mrsqty1!qty2)
'                mrsqty1.MoveNext
'            Loop
'            mrsqty1.Close
'        End If
'
'
'        If mQty <> 0 Then
'
'            Dim nRate As Double, nAmt As Double, nRateon As String, nsrl As String
'            Dim rsstock2 As New ADODB.Recordset
'
'            Dim mTaxPer As String, mAddTax As String, mAddTaxPer As String, mTaxAmt As String, mAddTaxAmt As String, mTaxable As String
'            Dim mSalesMan As String, mTaxCode, mTotAmt As String
'            mTotAmt = 0
'
'            rsstock2.Open "Select * from " + mTempStock + " Where Qty<0 And OrdNumber<>''", CnnDatabase, adOpenDynamic, adLockReadOnly
'            rsStock.Open "Select * from Stock Where 1 = 2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
'
'            ' Stock table
'            'nAmt = FindValue("Select Sum(Amt) from Stock Where Branch ='" + gBranch + "' And Yearcode='" + gYearcode + "' And Type='ISU' And Prefix ='" + gPrefix + "' And Srl ='" + msrl + "' and Qty>0")
'            nsrl = rsstock2!srl
'
'                  With rsStock
'                  rsstock2.MoveFirst
'                  Do While rsstock2.EOF <> True
'                      .AddNew
'                      Call NullValueChange(rsStock)
'                      !Yearcode = gYearcode
'                      !MainType = "SL"
'                      !SubType = "OC"
'                      !Type = "OCJ"
'                      !Prefix = gPrefix
'                      !srl = rsstock2!srl
'                      !Code = rsstock2!Code
'                      !sno = rsstock2!sno
'                      !Docdate = Format(DateDoc.mDocDate, "dd/mm/yyyy")
'                      !Party = FindValue("Select Code From Master Where Name = '" + cmbParty.text + "'")
'                      !FirstSNo = 1
'                      !wt = 0
'                      !CurrName = "INR"
'                      !CurrRate = 1
'                      !Qty = Val(rsstock2!Qty)
'                      !qty2 = Val(rsstock2!qty2)
'                      !zQty = !Qty * -1
'                      nRateon = FindValue("Select IsNull(Rateon,0) From Ordersstk Where Branch='" + gBranch + "' And  Yearcode = Left('" + rsstock2!OrdNumber + "',11) And Type = substring('" + rsstock2!OrdNumber + "',12,3) ANd Prefix = substring('" + rsstock2!OrdNumber + "',15,8) And Sno = substring('" + rsstock2!OrdNumber + "',23,5) And Srl = Right('" + rsstock2!OrdNumber + "',6)")
'                      !rATEON = nRateon
'                      nRate = FindValue("Select Rate From Ordersstk Where Yearcode+Type+Prefix+Sno+Srl='" + rsstock2!OrdNumber + "' And Branch ='" + gBranch + "'")
'                      !Rate = nRate
'                      !Disc = 0
'                      !DiscAmt = 0
'                      If nRateon = "0" Then
'                         !Amt = (Val(rsstock2!Qty) * Val(nRate))
'                         mTotAmt = Val(mTotAmt) + Abs(!Amt)
'                      Else
'                         !Amt = (Val(rsstock2!qty2) * Val(nRate))
'                         mTotAmt = Val(mTotAmt) + Abs(!Amt)
'                      End If
'                      If cmbExciseType.text = "EXCISABLE" Then
'                         !Exciseas = 2
'                      Else
'                         !Exciseas = 0
'                      End If
'                      !Store = rsstock2!Store
'                      !OrdNumber = rsstock2!OrdNumber
'                      !notinstock = 1
'
'                        mTaxCode = FindValue("select TaxCode From Orders Where  Branch='" + gBranch + "' And Yearcode = Left('" + rsstock2!OrdNumber + "',11) And Type = substring('" + rsstock2!OrdNumber + "',12,3) And Prefix = substring('" + rsstock2!OrdNumber + "',15,8) And Srl = Right('" + rsstock2!OrdNumber + "',6)")
'                        mTaxPer = FindValue("Select PCT From TaxMaster Where Code = '" + mTaxCode + "'")
'                        mAddTax = FindValue("Select AddTax From TaxMaster Where Code = '" + mTaxCode + "'")
'
'                        mTaxAmt = Round(((Val(mTotAmt) * Val(mTaxPer)) / 100), 0)
'                        If mAddTax <> "0" Then
'                            mAddTaxPer = FindValue("Select AddTax From TaxMaster Where Code = '" + mTaxCode + "'")
'                            mAddTaxAmt = Round(((Val(mTotAmt) * Val(mAddTaxPer)) / 100), 0)
'                        End If
'                        mTaxable = Val(mTaxAmt) + Val(mAddTaxAmt)
'                        mSalesMan = FindValue("select SalesMan From Orders Where Branch='" + gBranch + "' And  Yearcode = Left('" + rsstock2!OrdNumber + "',11) And Type = substring('" + rsstock2!OrdNumber + "',12,3) And Prefix = substring('" + rsstock2!OrdNumber + "',15,8) And Srl = Right('" + rsstock2!OrdNumber + "',6)")
'
'
'                      !TaxAmt = mTaxAmt
'                      !TaxCode = mTaxCode
'                      !Taxable = mTaxable
'                      !Branch = gBranch
'                      !SalesMan = mSalesMan
'                      !rateper = 1
'                      !MRP = 0
'                      !NewRate = mRate
'                      !mfgdate = datemfg.mDocDate
'                      !ExpDate = dateexpiry.mDocDate
'                      !chlndate = DateChln.mDocDate
'                      !OrdDate = FindValue("select top 1 Docdate From Orders Where Branch='" + gBranch + "' And  Yearcode = Left('" + rsstock2!OrdNumber + "',11) And Type = substring('" + rsstock2!OrdNumber + "',12,3) And Prefix = substring('" + rsstock2!OrdNumber + "',15,8) And Srl = Right('" + rsstock2!OrdNumber + "',6)")
'                      !invoiceQty = Val(rsstock2!Qty)
'                      !NewRateEntry = nRate
'                      !CRate = !Rate
'                      !factor = 1
'                      !UnitRate = nRate
'                      !ZQty1 = !Qty
'                      !QcDone = 1
'                      !Authorise = "A00"
'                      !PerUnit = lblunit.Caption
'                      !Unit = FindValue("Select Unit From Itemmaster Where Code ='" + rsstock2!Code + "'")
'                      !TouchValue = Trim(Str(mTouchValue))
'                      !HWSerial = gHWSerial
'                      !HWSerial2 = gHWSerial2
'                      !Narr = ""
'                      !Pending = rsstock2!Qty
'                      !Authorise = "A01"
'                      !AuthIds = gUser
'                      !HWSerial = gHWSerial
'                      !HWSerial2 = gHWSerial2
'                      !Cancelled = 0
'                      !FirstSNo = IIf(mRowSel = 1, 1, 0)
'                      !BillNumber = TxtSlipNO.text
'                      !EnteredBy = gUser
'                      !Batch = rsstock2!Batch
'                      !OrdNumber = rsstock2!OrdNumber
'                      !TouchValue = rsstock2!TouchValue
'                      rsstock2.MoveNext
'                    .Update
'                    Loop
'                End With
'
'         rsstock2.Close
'         rsStock.Close
'        Dim nRateTotal As Double
'
'
'
'       ' Save data in sales table
'        msqlstr = "Insert into Sales"
'        msqlstr = msqlstr + " (Maintype,subtype,YearCode,Branch,Type,Prefix,Srl,DocDate,Code,CurrName,CurrRate,Amt,Amt1,Val1,TaxAmt,AddTax,TaxCode,Qty,Taxable,SalesMan,ChlnDate,TouchValue,DelyCode,CrPeriod,AmtType,"
'        msqlstr = msqlstr + "  BrAmtType,HWSerial,HWSerial2,Party,Qty2,Authorise,AuthIds,EnteredBy) values"
'        msqlstr = msqlstr + " ('SL','OC','" + mYearCode + "','" + gBranch + "','OCJ','" + gPrefix + "','" + nsrl + "','" + Format(DateDoc.mDocDate, "dd-mmm-yyyy") + "','" + nPCode + "','INR',1," + mTotAmt + "," + mTotAmt + "," + mTotAmt + ","
'        msqlstr = msqlstr + " " + mTaxAmt + "," + mAddTax + ",'" + mTaxCode + "'," + Trim(Str(mQty)) + "," + mTaxable + ",'" + mSalesMan + "','" + Format(DateChln.mDocDate, "dd-mmm-yyyy") + "'," + Trim(Str(mTouchValue)) + ",'" + nPCode + "'," + Trim(Str(Val(mCrperiod))) + ",0,"
'        msqlstr = msqlstr + " 'FOB','" + gHWSerial + "','" + gHWSerial2 + "','" + nPCode + "'," + Trim(Str(mqty2)) + ",'A00','" + gUser + "','" + gUser + "')"
'
'        CnnDatabase.Execute msqlstr
'
'
'      ' ADDONOC
'        Dim msqlstr1 As String
'        msqlstr1 = "Insert into AddonOC"
'        msqlstr1 = msqlstr1 + " (YearCode,Branch,Type,Prefix,Srl,DocDate,TouchValue,HWSerial,HWSerial2,AuthIds,EnteredBy,Authorise) values"
'        msqlstr1 = msqlstr1 + " ('" + mYearCode + "','" + gBranch + "','OCJ','" + gPrefix + "','" + nsrl + "','" + Format(DateDoc.mDocDate, "dd-mm-yyyy") + "'," + Trim(Str(mTouchValue)) + ","
'        msqlstr1 = msqlstr1 + " '" + gHWSerial + "','" + gHWSerial2 + "','" + gUser + "','" + gUser + "','A00')"
'
'        CnnDatabase.Execute msqlstr1
'
'
'      ' Addonis
'        Dim mSqlStr2 As String
'        mSqlStr2 = "Insert into AddonIS"
'        mSqlStr2 = mSqlStr2 + " (YearCode,Branch,Type,Prefix,Srl,DocDate,TouchValue,HWSerial,HWSerial2,AuthIds,EnteredBy,Authorise) values"
'        mSqlStr2 = mSqlStr2 + " ('" + mYearCode + "','" + gBranch + "','OCJ','" + gPrefix + "','" + nsrl + "','" + Format(DateDoc.mDocDate, "dd-mmm-yyyy") + "'," + Trim(Str(mTouchValue)) + ","
'        mSqlStr2 = mSqlStr2 + " '" + gHWSerial + "','" + gHWSerial2 + "','" + gUser + "','" + gUser + "','A00')"
'
'        CnnDatabase.Execute mSqlStr2
'
'
'        Call nullvalueupdloop("Select * from sales where Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='OCJ' and prefix='" + mprefix + "' and srl='" + msrl + "'")
'        End If
'    End If
'
    CnnDatabase.CommitTrans
    PostSaveQuery mYearCode, gBranch, mtype, mprefix, msrl
    
    If gCompany = "PARIKH" And mAutoTransfer = True Then AutoTransferSave
    
    If UCase(EntryMode) = "Edit" Then
        cmdexit_Click
    Else
        DeleteData mTempStock, ""
        DeleteData mTempAlloc, ""
        DeleteData mTempItemAddon, ""
        DeleteData FrmItemAddon.mtempaddon, ""
        gridproduct.Rows = 1
        gridproduct.Rows = 2
        gridproduct.FixedRows = 1
        FrmAddon.BlankGrid
    End If
    TxtSlipNO.text = ""
    DropTable mTempItemAddon
    DropTable mTempStock
    DropTable mTempAlloc
End Function

Private Function defaultvariable()
    Dim rsType As New ADODB.Recordset
    With rsType
        .CursorLocation = adUseClient
        .Open "select * from doctypes where code='" + mtype + "' and ltrim(rtrim(branch))='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            mQtyLock = IIf(!LockQty = 0, False, True)
            lblheading.Caption = !Name + "-" + !Code
            If InStr(lblheading.Caption, "..-") <> 0 Then mAutoTransfer = True
            lblentrymode.Caption = gEntrymode + " Mode"
            mdefgodowncode = !DefaultStore
            mDefGodown = FindValue("select name from stores where code='" + !DefaultStore + "' and Branch='" + gBranch + "'")
            mdefprocess = FindValue("select processcode from ProcessMaster where ProcessCode='" + !Defprocess + "'")
            If mdefprocess <> "" Then
                'cmbprocess.text = mdefprocess
                'cmbprodprocess.text = mdefprocess
                If !LockProcess Then
   '                 cmbprocess.Enabled = False
                    cmbprodprocess.Enabled = False
                End If
            End If
            
            If mDefGodown <> "" And !LockStore = True Then
                cmbGodown.text = mDefGodown
                cmbGodown.Enabled = False
            End If
            If !LockBatchSrl Then txtbatch.Enabled = False
            If !LockRate Then Call txtrate.enableyesno(False)
'            If !DefaultMfgType = 0 Then
'                optmfg.Value = True
'            ElseIf !DefaultMfgType = 1 Then
'                optconsume.Value = True
'            'ElseIf !DefaultMfgType = 2 Then
'            '    optwastage.Value = True
'            End If
            
'            If !LockMfgType Then
'                optmfg.Enabled = False
'                optconsume.Enabled = False
'            '    optwastage.Enabled = False
'            End If
            mNegStock = IIf(!NegStock = True, "R", "")
            mQcRequire = !QcRequire
            'mWOReq = rsType!WOReq
            mWOReq = True
        End If
        .Close
    End With
    mNegStock = GetNegStock(mNegStock)
End Function

Private Sub optconsume_Click()
    'If cmdTransfer.Visible = True Then cmdTransfer.Enabled = False: cmdTransfer.Tag = ""
End Sub
Private Sub optmfg_Click()
    'If mAutoTransfer = True Then cmdTransfer.Enabled = True
End Sub
Private Sub optwastage_Click()
    cmbGodown.Enabled = True
    'If mAutoTransfer = True Then cmdTransfer.Enabled = True
End Sub
Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
End Sub
Private Sub PrintDoc_PrintDoc()
    pointerglass
    Dim i As Integer
    For i = 1 To printdoc.NosofCopy
        Call PrintVoucher(gYearcode, gType, gPrefix, gSrl, printdoc.mdesignname)
    Next
    printdoc.Visible = False
    pointerdefault
End Sub

Private Sub Text1_Change()

End Sub

Private Sub txtamt1_LostFocus()
     billamtcalc
End Sub

Private Sub txtbatch_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
Private Sub txtParentBatch_DBlClick()
    'Edit by ritesh on 02-July-2011
    If CheckPeriodLock(mtype, Format(DateDoc.mDate, "dd-mmm-yyyy")) = True Then
        DateDoc.datesetfocus
        Exit Sub
        Unload Me
    End If
'    txtParentBatch.text = "": txtParentBatch.ToolTipText = ""
    With frmpickdata
        .Tag = "ParentBatch"
        .mRepStr = "Select S.YearCode,S.Type as [Type],S.Prefix,S.Srl as [Srl],S.Sno,S.DocDate as [Doc Date],S.Code as [Item Code],I.Name as [Item Name],S.Batch,Sum(S.Qty) as Qty,Sum(S.Pending) as Pending " _
            & " From Stock S" _
            & " Inner Join ItemMaster I on I.Code=S.Code" _
            & " where S.SubType='GT' And S.Store='" + mdefgodowncode + "' And S.NotinStock=0 And S.Pending>0 And S.Qty>0 " _
            & " " + IIf(TxtWoNumber.text <> "", " And S.WONumber='" + TxtWoNumber.text + "'", "") _
            & " And Batch in (Select Distinct Batch From Stock a where Store='" + mdefgodowncode + "' And NotinStock=0 Group By Batch Having Sum(Qty)>0)" _
            & " Group By S.YearCode,S.Type,S.Prefix,S.Srl,S.Sno,S.DocDate,S.Code,I.Name,S.Batch" _
            & " Order by S.DocDate,I.Name"
        .mMultiSelect = False
        .Show vbModal
        If .Tag <> "" Then
            'txtParentBatch.text = .Tag
            'txtParentBatch.ToolTipText = Val(FindValue("Select Pending from Stock where YearCode='" + Left(txtParentBatch.text, 11) + "' And Branch='" + gBranch + "' And Type='" + Mid(txtParentBatch.text, 12, 3) + "' And Prefix='" + Mid(txtParentBatch.text, 15, 8) + "' And Sno='" + Mid(txtParentBatch.text, 23, 5) + "' And Srl='" + Right(txtParentBatch.text, 6) + "'"))
            'If txtwonumber.text = "" Then txtwonumber.text = FindValue("Select WoNumber from Stock where YearCode='" + Left(txtParentBatch.text, 11) + "' And Branch='" + gBranch + "' And Type='" + Mid(txtParentBatch.text, 12, 3) + "' And Prefix='" + Mid(txtParentBatch.text, 15, 8) + "' And Sno='" + Mid(txtParentBatch.text, 23, 5) + "' And Srl='" + Right(txtParentBatch.text, 6) + "'")
        End If
    End With
    Unload frmpickdata
End Sub
Private Sub txtParentBatch_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtIssueNo123_Change()

End Sub

Private Sub txtprodnarr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       cmdaccept.SetFocus
    End If
End Sub

Private Sub txtprodwonumber_DblClick()
    If gCompany <> "SURAJ" Then Exit Sub
    With frmpickdata
        If gCompany = "SURAJ" Then
            If mtype = "MWL" Then
                .mRepStr = " from workorderstk as a inner join itemmaster on itemmaster.code=a.code"
                .mRepStr = frmpickdata.mRepStr + " order by a.docdate,a.type,a.srl"
            Else
                .mRepStr = " from workorder as a" & _
                    " inner join itemmaster on itemmaster.code=a.code"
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
                .mRepStr = .mRepStr + " order by a.docdate,a.type,a.srl"
            End If
        Else
            .mRepStr = " from workorder as a" & _
                " inner join itemmaster on itemmaster.code=a.code" & _
                " order by a.docdate,a.type,a.srl"
        End If
        .mRepCode = "PICKDATA - WORKORDER"
        .lblheading.Caption = "Pick from Work Order"
        .Tag = "WorkOrder"
        .Show vbModal
        txtprodwonumber.text = .Tag
        'If gCompany = "SURAJ" Then PickWorkOrder
    End With
    Unload frmpickdata
End Sub

Private Sub txtprodwonumber_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtqty_LostFocus()
    If Val(txtqty2.text) = 0 Then Call allocation.UnitConvertion(cmbItemCode.text, mtype, mprefix, msrl, txtsno.text, TxtQty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, True)
    Call txtamt.GetData(txtrate.text * (TxtQty.text / IIf(txtper.text = 0, 1, txtper.text)))
End Sub

Private Sub txtQty_nextsetfocus()
    txtrate.SetFocus
End Sub

Public Function PickWorkOrder()
   ' lblCycle.Caption = FindValue("Select IsNull(Max(ProcessStage),0) from Stock where Store='" + mdefgodowncode + "' and WoNumber='" + txtprodwonumber.text + "'")
    mFinalStore = FindValue("Select F021 from addonwo where Branch='" + gBranch + "' And YearCode+Type+Prefix+Srl='" + txtprodwonumber.text + "'")
    mGodown = FindValue("Select code from Stores where Branch='" + gBranch + "' and name='" + cmbGodown.text + "'")
    mLastCycle = False
    mCurrCycle = 0
    mWoParent = ""
    mLotQty = 0
    mLotQty2 = 0
    mWoParent = txtprodwonumber.text
   ' txtbatch.text = FindValue("select IsNull(F020,'') from AddonWo where  Branch='" + gBranch + "' And yearcode+type+prefix+srl='" + txtprodwonumber.text + "'")
    If gCompany = "SURAJ" Then
        Dim mPassCycle As String
        'mPassCycle = FindValue("select IsNull(F023,'') from AddonWo where yearcode+type+prefix+srl='" + txtprodwonumber.text + "'")
        'mPassCycle = FindValue("select IsNull(F023,'') from AddonWo where yearcode+type+prefix+srl='" + txtprodwonumber.text + "'")
        
        If mtype = "MP3" Or mtype = "MP7" Or mtype = "MWR" Then mFinalStore = mGodown
        
        If mFinalStore = mGodown Then
            mLastCycle = True
            Dim rsworkorder As New ADODB.Recordset
            rsworkorder.CursorLocation = adUseClient
            rsworkorder.Open "select * from workorder where Branch='" + gBranch + "' And yearcode+type+prefix+srl='" + txtprodwonumber.text + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            If rsworkorder.EOF = False Then
                mWoParent = rsworkorder!Yearcode + rsworkorder!Type + rsworkorder!Prefix + rsworkorder!srl
                TxtQty.GetData rsworkorder!Qty
                txtqty2.GetData rsworkorder!Qty2
                cmbItemCode.text = rsworkorder!Code
                
                'rsItemCode.MoveFirst
                'rsItemCode.Find ("code='" + rsworkorder!code + "'")
                'If rsItemCode.EOF = False Then
                '    cmbitemname.text = rsItemCode!Name
                '    lblunit.Caption = rsItemCode!Unit
                'End If
                
                cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
                lblunit.Caption = FindValue("Select IsNull(Unit,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
                
                cmbitemcode_Validate False
                Call allocation.GetData(rsworkorder!Code)
                Call allocation.PickDataFromTable(rsworkorder)
                Call TxtQty.GetData(rsworkorder!Qty)
                moOd = rsworkorder!xOd
                moThk = rsworkorder!xThk
                
                If gCompany = "SURAJ" Then
                    For i = 0 To cmbunit2.ListCount - 1
                        cmbunit2.ListIndex = i
                        If cmbunit2.text = "Pcs" Then
                            Exit For
                        End If
                    Next
                    Call allocation.UnitConvertion(cmbItemCode.text, mtype, mprefix, msrl, txtsno.text, TxtQty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, True)
                End If
                
                If rsworkorder!Type <> "WPL" Then
                    Dim rsWoAddon As New ADODB.Recordset, mNos As Currency, mNewCycle As Integer
                    OpenRsView rsWoAddon, "AddonWo", "YearCode='" + rsworkorder!Yearcode + "' and Branch='" + rsworkorder!Branch + "' and Type='" + rsworkorder!Type + "' and Prefix='" + rsworkorder!Prefix + "' and Srl='" + rsworkorder!srl + "'"
                    If rsWoAddon.EOF = False Then
                        mNewCycle = 0
                        mWoParent = rsworkorder!Yearcode + rsworkorder!Type + rsworkorder!Prefix + rsworkorder!srl
                        'mCurrCycle = Val(lblCycle.Caption)
                        If mCurrCycle = 0 Then mCurrCycle = 1
                        'FrameCycle.Visible = True
                        mLastCycleStage = rsWoAddon!F021
                        mGodown = FindValue("Select code from Stores where Branch='" + gBranch + "' and name='" + cmbGodown.text + "'")
                        
                        'If mType = "MP7" Or mType = "MP3" Then
                        If mtype = "MP3" Then
                            mNewCycle = mCurrCycle
                            If mCurrCycle = 1 Then mCurrCycle = mCurrCycle + 1
                            mLastCycleStage = mGodown
                        End If
                        
                        If mGodown = mLastCycleStage Then
                            mLastCycle = True
                            Dim mNo As Integer
                            mNo = 0
                            If mCurrCycle = 1 Then
                                mNo = 29
                            ElseIf mCurrCycle = 2 Then
                                mNo = 40
                            ElseIf mCurrCycle = 3 Then
                                mNo = 51
                            ElseIf mCurrCycle = 4 Then
                                mNo = 62
                            ElseIf mCurrCycle = 5 Then
                                mNo = 73
                            ElseIf mCurrCycle = 6 Then
                                mNo = 84
                            ElseIf mCurrCycle = 7 Then
                                mNo = 95
                            ElseIf mCurrCycle = 8 Then
                                mNo = 106
                            End If
                            msOd = ""
                            msThk = ""
                            msLength = ""
                            If mNo > 0 Then
                                msOd = rsWoAddon.Fields("F" + IIf(mNo > 99, Trim(Str(mNo)), "0" + Trim(Str(mNo))))
                                msThk = rsWoAddon.Fields("F" + IIf(mNo + 1 > 99, Trim(Str(mNo + 1)), "0" + Trim(Str(mNo + 1))))
                                mNos = Val(rsWoAddon.Fields("F" + IIf(mNo + 2 > 99, Trim(Str(mNo + 2)), "0" + Trim(Str(mNo + 2)))))
                                msLength = rsWoAddon.Fields("F" + IIf(mNo + 4 > 99, Trim(Str(mNo + 4)), "0" + Trim(Str(mNo + 4))))
                                allocation.ChangeOdThk msOd, msThk, msLength
                                
                                If Val(mNos) <> 0 Then
                                    TxtQty.GetData 0
                                    txtqty2.GetData Val(mNos)
                                    txtqty2_LostFocus
                                End If
                            End If
                        End If
                    End If
                    rsWoAddon.Close
                Else
'                    FrameCycle.Visible = False
                End If
                
                'Changed on 21-04-2010 for SINK related changes in STD Plant
                If mtype = "MTD" Then
                    TxtQty.GetData Val(FindValue("Select Top 1 IsNull(Qty,0) From Stock where  Branch='" + gBranch + "' And WoNumber='" + txtprodwonumber.text + "' and Store='" + mGodown + "' and SubType='GT' and Qty>0 order by ProcessStage desc"))
                    txtqty2.GetData Val(FindValue("Select Top 1 IsNull(Qty2,0) From Stock where  Branch='" + gBranch + "' And WoNumber='" + txtprodwonumber.text + "' and Store='" + mGodown + "' and SubType='GT' and Qty>0 order by ProcessStage desc"))
                End If
            End If
            rsworkorder.Close
        
        Else  'If mfg. process is not drawbench than pick from Goods Trsnf. Entry
            
            Dim rsGTN As New ADODB.Recordset
            OpenRsView rsGTN, "Stock", "WoNumber='" + txtprodwonumber.text + "' and Store='" + mGodown + "' and SubType='GT' and Qty>0 order by ProcessStage desc"
            If rsGTN.EOF = False Then
                mCurrCycle = rsGTN!ProcessStage
                'lblCycle.Caption = mCurrCycle
                'FrameCycle.Visible = True
                TxtQty.GetData rsGTN!Qty
                txtqty2.GetData rsGTN!Qty2
                cmbItemCode.text = rsGTN!Code
                
                'rsItemCode.MoveFirst
                'rsItemCode.Find ("code='" + rsGTN!code + "'")
                'If rsItemCode.EOF = False Then
                '    cmbitemname.text = rsItemCode!Name
                '    lblunit.Caption = rsItemCode!Unit
                'End If
                cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
                lblunit.Caption = FindValue("Select IsNull(Unit,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
                
                
                cmbitemcode_Validate False
                cmbunit2.text = rsGTN!Unit2
                Call allocation.GetData(rsGTN!Code)
                Call allocation.PickDataFromTable(rsGTN)
                Call TxtQty.GetData(rsGTN!Qty)
            End If
            rsGTN.Close
        End If
        
        'MPD Plant
        If InStr(txtprodwonumber.text, "WML") <> 0 Or InStr(txtprodwonumber.text, "WPL") <> 0 Then
            OpenRsView rsAddon, "AddonWo", "YearCode+Type+Prefix+Srl='" + txtprodwonumber.text + "'"
            If rsAddon.EOF = False Then
                If mGodown = "100074" Then  'Bar Cutting
                    TxtQty.text = rsAddon!F168
                    txtqty2.text = rsAddon!F167
                    allocation.ChangeOdThk rsAddon!F164, rsAddon!F165, rsAddon!F166
                ElseIf mGodown = "100075" Then  'Hot Finish
                    OpenRsView rsworkorder, "Workorder", "YearCode+Type+Prefix+Srl='" + txtprodwonumber.text + "'"
                    If rsworkorder.EOF = False Then
                        cmbItemCode.text = rsworkorder!Code
                        cmbitemcode_KeyPress 13
                        allocation.PickDataFromTable rsworkorder
                    End If
                    TxtQty.text = rsAddon!F178
                    txtqty2.text = rsAddon!F177
                    allocation.ChangeOdThk rsAddon!F174, rsAddon!F175, rsAddon!F176
                    'Call allocation.ChangeAllocation("Grade", addon!F173)
                ElseIf mGodown = "100078" Then      'End CUtting
                    TxtQty.text = rsAddon!F188
                    txtqty2.text = rsAddon!F187
                    allocation.ChangeOdThk rsAddon!F184, rsAddon!F185, rsAddon!F186
                    'allocation.ChangeAllocation "Grade", addon!F183
                End If
            End If
            rsAddon.Close
        End If
        
        If mtype = "MWL" Then
            optconsume.Value = True
        End If
    End If
End Function
Private Sub txtqty2_LostFocus()
    If Val(TxtQty.text) = 0 Then Call allocation.UnitConvertion(cmbItemCode.text, mtype, mprefix, msrl, txtsno.text, TxtQty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, False)
    Call txtamt.GetData(txtrate.text * (TxtQty.text / IIf(txtper.text = 0, 1, txtper.text)))
End Sub

Private Sub txtquickprod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then If cmdprodadd.Enabled = True Then cmdprodadd.SetFocus
End Sub

Private Sub txtquickprod_LostFocus()
    If cmbParty.ListIndex = -1 Then Exit Sub
    If txtquickprod.text <> "" Then
        Dim mStore As String
        Dim mWO As String
        'If cmbprocess.text <> "" Then
        mStore = FindValue("select Isnull(DefaultStore,'') from doctypes where code='" + mtype + "' and ltrim(rtrim(branch))='" + gBranch + "'")
        'End If
        
        If mStore = "" Then mStore = mdefgodowncode
        'Add by Ritesh 13-Apr-2011
        mWO = TxtWoNumber.text
        
        If mDefGodown <> mStore Then
            mdefgodowncode = mStore
            mDefGodown = FindValue("Select IsNull(Name,'') from Stores where Code='" + mdefgodowncode + "' And Branch='" + gBranch + "'")
            If cmbGodown.Enabled = True Then
                cmbGodown.text = mDefGodown
            Else
                cmbGodown.Enabled = True
                cmbGodown.text = mDefGodown
                cmbGodown.Enabled = False
            End If
        End If
        If txtquickprod.text <> "" Then
            mBatch = Mid(txtquickprod.text, 2, Len(txtquickprod.text) - 1)
            If FindValue("Select IsNull(Batch,'') from " + mTempStock + " where Batch='" + mBatch + "' and branch='" + gBranch + "'") = mBatch Then
                MsgBox "This Batch is already selected", vbOKOnly + vbInformation
                Exit Sub
            End If
            
            Dim mBatchQty As Currency, mBatchQty2 As Currency
            mBatchQty = Val(FindValue("select IsNull(sum(qty),0) as qty from stock where store='" + mStore + "' and batch='" + mBatch + "' and NotinStock=0 and branch='" + gBranch + "'"))
            mBatchQty2 = Val(FindValue("select IsNull(sum(qty2),0) as qty from stock where store='" + mStore + "' and batch='" + mBatch + "' and NotinStock=0 and branch='" + gBranch + "' "))
            
            'Change BY Ritesh on 13-Apr-2011
            'mBatchQty = Val(FindValue("select IsNull(sum(qty),0) as qty from stock where store='" + mStore + "' and batch='" + mBatch + "' and NotinStock=0 and code in (select code from itemmaster where flag='L' or Code like 'SCR%' or Code in (Select Code From WorkOrderStk where YearCode+Type+Prefix+Srl='" + txtwonumber.text + "' And Branch='" + gBranch + "') order by code) "))
            If mBatchQty > 0 Then
                OpenRsView rsStock, "Stock", "batch='" + mBatch + "' And Store='" + mStore + "' and Branch='" + gBranch + "' order by touchvalue desc", ""
                With rsStock
                    If .RecordCount > 0 Then
                        .MoveFirst
                        mSno = FindSno(FindValue("select isnull(max(sno),'') as sno from " + mTempStock + " Where Left(Sno,1)='0'"))
                        OpenRsAdd rstemp, mTempStock, ""
                        rstemp.AddNew
                        NullValueChange rstemp
                        rstemp!Code = rsStock!Code
                        rstemp!Yearcode = gYearcode
                        rstemp!MainType = "IV"
                        rstemp!SubType = gSubtype
                        rstemp!Type = mtype
                        rstemp!Prefix = ""
                        rstemp!srl = ""
                        rstemp!Branch = gBranch
                        rstemp!sno = mSno
                        'rstemp!Code = !Code
                        rstemp!notinstock = 0
                        rstemp!CurrName = "INR"
                        rstemp!CurrRate = 1
                        rstemp!Party = FindValue("Select Code From Master Where Name = '" + cmbParty.text + "'")
                        rstemp!Docdate = datemfg.mDocDate
                        'rstemp!qty = Abs(!qty) * -1
                        rstemp!Qty = Abs(mBatchQty) * -1
                        'rstemp!Qty2 = Abs(!Qty2) * -1
                        rstemp!Qty2 = Abs(mBatchQty2) * -1
                        rstemp!Unit = rsStock!Unit
                        ''.Fields("perunit") = IIf(chkactrateon.Value = 1, lblunit1.Caption, lblunit.Caption)
                        rstemp!Rate = !Rate
                        rstemp!Amt = Round(rsStock!Qty * rsStock!Amt, 2)
                        rstemp!UnitRate = rsStock!UnitRate
                        rstemp!rateper = rsStock!rateper
                       ' rstemp!xgrade = rsStock!xgrade
                       ' rstemp!xGuage = rsStock!xGuage
                       ' rstemp!xColor = rsStock!xColor
                       ' rstemp!xThickness = rsStock!xThickness
                       ' rstemp!xWidth = rsStock!xWidth
                       ' rstemp!xLength = rsStock!xLength
                        rstemp!Store = mdefgodowncode
                        rstemp!Batch = rsStock!Batch
                        rstemp!mfgdate = datemfg.mDocDate
                        rstemp!ExpDate = dateexpiry.mDocDate
                        rstemp!chlndate = DateChln.mDocDate
                        rstemp!Taxable = rsStock!Amt
                        rstemp!acceptedqty = rsStock!Qty
                        rstemp!Pending = 0
                        rstemp!Authorise = "A01"
                        rstemp!AuthIds = gUser
                        rstemp!prodate = DateDoc.mDocDate
                        rstemp!HWSerial = gHWSerial
                        rstemp!HWSerial2 = gHWSerial2
                        rstemp!Cancelled = 0
                        
                        'rstemp!processcode = cmbProcess.text
                        'rstemp!Machine = cmbprodmachine.text
                        rstemp!Wonumber = IIf(TxtWoNumber.text <> "", TxtWoNumber.text, "")
                        rstemp!Narr = rsStock!Narr
                        optconsume.Value = True
                        For i = 0 To rstemp.Fields.Count - 1
                            If UCase(Mid(rstemp.Fields(i).Name, 1, 1)) = "X" Then
                                rstemp.Fields(i) = rsStock.Fields(rstemp.Fields(i).Name)
                            End If
                        Next
                        rstemp.Update
                        rstemp.Close
                        Call griddataentrysetting("DataEntry - MFG Process", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store  and stores.branch=a.branch oRDER bY sno", gridproduct)
                        gridproduct.TopRow = gridproduct.Rows - 1
                        cmbItemCode.Locked = True
                        cmbItemCode.Enabled = False
                        lblMfg.Caption = ":- "
                        lblConsume.Caption = ":- "
                        lblMfg2.Caption = "/ "
                        lblConsume2.Caption = "/ "
                        'lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
                        'lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty)),0) from " + mTempStock + " where Qty<0")))
                        'lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
                        'lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty2)),0) from " + mTempStock + " where Qty<0")))
                        
                        lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit='Kgs' Then Qty Else Qty2 End),0) from " + mTempStock + " where Qty>0")))
                        lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(case when Unit='Kgs' Then Qty Else Qty2 End)),0) from " + mTempStock + " where Qty<0")))
                        lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit='Kgs' Then Qty2 Else Qty End),0) from " + mTempStock + " where Qty>0")))
                        lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Case when Unit='Kgs' then Qty2 Else Qty End)),0) from " + mTempStock + " where Qty<0")))

                    End If
                End With
                rsStock.Close
            Else
                MsgBox "Dear " + gUser + "," + Chr(13) + "Batch Not Found", vbOKOnly + vbInformation
            End If
            End If
        txtquickprod.text = ""
        txtquickprod.SetFocus
     End If
End Sub
Private Sub txtrate_LostFocus()
    Call txtamt.GetData(txtrate.text * (TxtQty.text / IIf(txtper.text = 0, 1, txtper.text)))
End Sub
Sub txtrate_nextsetfocus()
    'If cmbprodmachine.Enabled Then cmbprodmachine.SetFocus
End Sub
Private Function SurajConsumeSave()
    If entrymodep = "Add" And optmfg.Value = True And gCompany = "SURAJ" Then
        Dim rstemp As New ADODB.Recordset, rsTransfer As New ADODB.Recordset
        OpenRsView rsTransfer, "Stock", " WONumber='" + txtprodwonumber.text + "' And SubType='GT' and Store='" + mGodown + "' and Qty>0 order by ProcessStage Desc"
        rstemp.CursorLocation = adUseClient
        rstemp.Open "select * from " + mTempStock + " where sno='" + txtsno.text + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rstemp.EOF = False Then
            rsStock.CursorLocation = adUseClient
            rsStock.Open "select * from " + mTempStock, CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            rsStock.AddNew
            NullValueChange rsStock
            mSno = txtsno.text
            mSno = FindSno(mSno)
            Dim n As Integer
            For i = 0 To rstemp.Fields.Count - 1
                rsStock.Fields(rstemp.Fields(i).Name) = rstemp.Fields(i)
            Next
            If moOd <> "" Then rsStock!xOd = moOd
            If moThk <> "" Then rsStock!xThk = moThk
            If moLength <> "" Then rsStock!xLength = moLength
            rsStock!sno = mSno
            rsStock!Qty = rsStock!Qty * -1
            rsStock!Qty2 = rsStock!Qty2 * -1
            rsStock!QcRequire = False
            rsStock!notinstock = 0
            rsStock!QcDone = 1
            If rsTransfer.RecordCount > 0 Then
                rsStock!Code = rsTransfer!Code
                For i = 0 To rsTransfer.Fields.Count - 1
                    If UCase(Left(rsTransfer.Fields(i).Name, 1)) = "X" Then
                        rsStock.Fields(rsTransfer.Fields(i).Name) = rsTransfer.Fields(i)
                    End If
                Next
                rsStock!Qty = rsTransfer!Qty * -1
                rsStock!Qty2 = rsTransfer!Qty2 * -1
            End If
            rsStock.Update
            rsStock.Close
        End If
        rstemp.Close
    End If
End Function
Private Function GetDataEdit()
    rsStock.CursorLocation = adUseClient
    rsStock.Open "Select * From Stock Where Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        rsStock.MoveFirst
        Call DateDoc.getdate(rsStock!Docdate)
        txtsrl.text = msrl
        If rsStock!Shift <> 0 Then cmbshift.text = rsStock!Shift
        'ComboDataSelect cmbMachine, rsStock!Machine
        txtprodnarr.text = rsStock!Narr
        Dim mPName As String, mPCode1 As String, msubtype As String
        mPName = FindValue("Select Name From Master where Code = '" + rsStock!Party + "'")
        mPCode1 = rsStock!Party
        ComboDataSelect cmbParty, mPName
        msubtype = rsStock!SubType
        cmbParty.Enabled = False
        txtsrl.text = rsStock!srl
        TxtSlipNO.text = rsStock!IssueNo
        TxtWoNumber.text = rsStock!OrdNumber
        TxtWoNumber.Locked = True
        If rsStock!Exciseas = 2 Then
            cmbExciseType.text = "EXCISABLE"
        Else
            cmbExciseType.text = "NON-EXCISABLE"
        End If
        'TxtSlipNO.text = rsStock!IssueNo
        Call DateChln.getdate(rsStock!chlndate)
        'lblMfg.Caption = "Total Mfg. " + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from Stock where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "' and Qty>0")))
        'lblConsume.Caption = "Total Consume " + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty)),0) from Stock where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "' and Qty<0")))
    End If
    rsStock.Close
    'cmbMachine.Enabled = True
    
    CnnDatabase.Execute "insert into " + mTempStock + " Select * from Stock where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
    CnnDatabase.Execute "Insert into " + mTempItemAddon + " Select * From Addon@D where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And Type='" + gType + "' And Prefix='" + gPrefix + "' And Srl='" + gSrl + "'"
    
    rsStock.Open "Select Distinct OrdNumber From Stock Where Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "' And OrdNUmber<>'' And Qty>0", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF <> True Then
        rsStock.MoveFirst
        Do While rsStock.EOF <> True
            mOrdNumber = mOrdNumber + "'" + rsStock!OrdNumber + "',"
            rsStock.MoveNext
        Loop
    End If
    rsStock.Close
    
   ' If mOrdNumber <> "" Then
   '         mOrdNumber = Mid(mOrdNumber, 1, Len(mOrdNumber) - 1)
   ' End If
    
    Call griddataentrysetting("DataEntry - MFG Process", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch = '" + gBranch + "' order by sno", gridproduct)
        lblMfg.Caption = ":- "
        lblConsume.Caption = ":- "
        lblMfg2.Caption = "/ "
        lblConsume2.Caption = "/ "
      '  lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
      '  lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty)),0) from " + mTempStock + " where Qty<0")))
      '  lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
      '  lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(Qty2)),0) from " + mTempStock + " where Qty<0")))
        lblMfg.Caption = lblMfg.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit = 'Nos' Then Qty2 Else Qty End),0) from " + mTempStock + " where Qty>0")))
        lblConsume.Caption = lblConsume.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(case when Unit = 'Nos' Then Qty2 Else Qty End)),0) from " + mTempStock + " where Qty<0")))
        lblMfg2.Caption = lblMfg2.Caption + CStr(Val(FindValue("Select IsNull(Sum(case when Unit = 'Nos' Then Qty Else Qty2 End),0) from " + mTempStock + " where Qty>0")))
        lblConsume2.Caption = lblConsume2.Caption + CStr(Val(FindValue("Select IsNull(Abs(Sum(case when Unit = 'Nos' Then Qty Else Qty2 End)),0) from " + mTempStock + " where Qty<0")))
    
'    If msubtype = "FS" Then
'        Dim rsStocknew As New ADODB.Recordset, rsPurch As New ADODB.Recordset, mPurchaseBill As String
'
'        OpenRsView rsStocknew, "Stock", "Branch ='" + gBranch + "' And Yearcode ='" + gYearcode + "' And Type ='ICJ' And Prefix ='" + mprefix + "' And Srl ='" + gSrl + "'", "", "YearCode+Type+Prefix+Sno+Srl as Link"
'
'
'        If rsStocknew.EOF <> True Then
'            Do While rsStocknew.EOF <> True
'                rsPurch.Open "Select Distinct Srl from Stock Where Chlnnumber = '" + rsStocknew!Link + "' And Subtype ='RP' And Party ='" + mPCode1 + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
'                If rsPurch.EOF <> True Then
'                    mPurchaseBill = mPurchaseBill + rsPurch!srl
'                End If
'                rsPurch.Close
'                rsStocknew.MoveNext
'            Loop
'        End If
'        rsStocknew.Close
'
'        If mPurchaseBill <> "" Then
'            MsgBox "Challan no already adjusted, change to view mode", vbOKOnly + vbInformation
'            gEntrymode = "PRINT Mode"
'            lblentrymode.Caption = gEntrymode
'            Cmdsave.Enabled = False
'            gridproduct.Enabled = False
'            cmdprodadd.Enabled = False
'            cmdprodchange.Enabled = False
'            cmdproddelete.Enabled = False
'            cmdAddon.Enabled = False
'            cmdAdjustchln.Enabled = False
'            CmdOAAdjust.Enabled = False
'            txtquickprod.Enabled = False
'            TxtSlipNO.Enabled = False
'            cmbExciseType.Enabled = False
'            txtsrl.Enabled = False
'        End If
'    End If
    
   ' If UCase(gEntrymode) = "DELETE" Then
'        If mPurchaseBill <> "" Then
'            MsgBox "Challan no already adjusted, change to view mode", vbOKOnly + vbInformation
'            gEntrymode = "PRINT"
'            Cmdsave.Enabled = False
'            gridproduct.Enabled = False
'            If mPurchaseBill <> "" Then
'                MsgBox "Challan no already adjusted, change to view mode", vbOKOnly + vbInformation
'                gEntrymode = "PRINT"
'            End If
'        End If
        
        
        ' for job by us check sales bill pankaj-5-11-12
'    Dim rsStk As New ADODB.Recordset, rsSal As New ADODB.Recordset, mSALBill As String
'    OpenRsView rsStk, "Stock", "Branch ='" + gBranch + "' And Yearcode ='" + gYearcode + "' And Type ='OCJ' And Prefix ='" + mprefix + "' And Srl ='" + gSrl + "'", "", "YearCode+Type+Prefix+Sno+Srl as Link"
'
'    If rsStk.EOF <> True Then
'        Do While rsStk.EOF <> True
'            rsSal.Open "Select Distinct Srl from Stock Where  Branch='" + gBranch + "' And Chlnnumber = '" + rsStk!Link + "' And Subtype ='RS' And Party ='" + mPCode1 + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
'            If rsSal.EOF <> True Then
'                mSALBill = mSALBill + rsSal!srl
'            End If
'            rsSal.Close
'            rsStk.MoveNext
'        Loop
'    End If
'    rsStk.Close
'
'    If mSALBill <> "" Then
'        MsgBox "Challan no already adjusted, change to view mode", vbOKOnly + vbInformation
'        gEntrymode = "PRINT"
'    End If
'
    
    If UCase(gEntrymode) = "DELETE" Then
            cmdSave.Caption = "Delete"
            gridproduct.Enabled = False
    End If
    
    If UCase(gEntrymode) = "PRINT" Then
        cmdSave.Enabled = False
        printdoc.getdesigndata gSubtype
        printdoc.Top = (FrmSubCont.Height - printdoc.Height) / 2
        printdoc.Left = (FrmSubCont.Width - printdoc.Width) / 2
        printdoc.Visible = True
    End If
    
'End If
FrmAddon.msubtype = msubtype
FrmAddon.SetData
FrmAddon.GetDataEdit
End Function
    
Private Sub txtWoNumber_DblClick()
   'Exit Sub
    'Edit by ritesh on 02-July-2011
    If CheckPeriodLock(mtype, Format(DateDoc.mDate, "dd-mmm-yyyy")) = True Then
        DateDoc.datesetfocus
        Exit Sub
        Unload Me
    End If
    
    'If cmbMachine.text = "" Then
    '   MsgBox "Machine not Selected, first Select Machine", vbOKOnly + vbInformation
    '   cmbMachine.SetFocus
    '   Exit Sub
    'Else
    
    If TxtWoNumber.text = "" Then
        With frmpickdata
            If gCompany = "SURAJ" Then
                .Tag = "POrder"
                .mFormOpen = FrmSubCont.Name
                .mMultiSelect = False
                .Show vbModal
                If .Tag <> "" Then TxtWoNumber.text = .Tag
            End If
        End With
    End If
     
    Unload frmpickdata
End Sub
    
Private Sub txtwonumber_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub ParikhBarCodePrint()
    Dim mPrinter As Printer
    Dim mDesign As String
    Dim mprintername As String
    
    If FindValue("SELECT Ltrim(rTrim(Code)) From " + gnTfatSet + ".Dbo.TfatFormats WHERE Code = '" + mDesign + "'") = "" Then Exit Sub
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
    
    For Each mPrinter In Printers
        If mPrinter.DeviceName = mprintername Then
           Set Printer = mPrinter
        End If
    Next
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + mDesign + "' and y1<" + Trim(Str(mColHeader)) + " Order by x1,y1", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from Stock a" & _
            " inner join itemmaster on itemmaster.code=a.code" & _
            " left outer join " + mTempItemAddon + " as b on b.sno=a.sno" & _
            " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'" & _
            " where a.Yearcode='" + gYearcode + "' And a.Branch='" + gBranch + "' and a.Type='" + mtype + "' And a.Prefix='" + mprefix + "' and a.Sno='00001' and a.Srl='" + msrl + "'"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Sub

Private Function PrintVoucher(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xdesignname As String)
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
    If gType = "ISU" Then
        If rsDocDesign.EOF = False Then
'            msqlstr = " from stock S "
'            msqlstr = msqlstr + " left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
'            msqlstr = msqlstr + " left outer join stock s2 on s.branch=s2.branch and substring(cast(s.narr as varchar(68)),35,33)=s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
'            msqlstr = msqlstr + " left outer join stock s3 on s.branch=s3.branch and substring(cast(s.narr as varchar(101)),69,33)=s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
'            msqlstr = msqlstr + " left outer join stock s4 on s.branch=s4.branch and substring(cast(s.narr as varchar(136)),103,33)=s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
'            msqlstr = msqlstr + " left outer join stock s5 on s.branch=s5.branch and substring(cast(s.narr as varchar(172)),137,33)=s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
'            msqlstr = msqlstr + " left outer join Stock m1 on s1.branch=m1.branch and s1.batch=m1.batch and m1.type='MAJ' and m1.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m2 on s2.branch=m2.branch and s2.batch=m2.batch and m2.type='MAJ' and m2.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m3 on s3.branch=m3.branch and s3.batch=m3.batch and m3.type='MAJ' and m3.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m4 on s4.branch=m4.branch and s4.batch=m4.batch and m4.type='MAJ' and m4.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m5 on s5.branch=m5.branch and s5.batch=m5.batch and m5.type='MAJ' and m5.qty<0"
'            msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
'            msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s1.qty,s2.qty,s3.qty,s4.qty,s5.qty,s1.srl,s2.srl,s3.srl,s4.srl,s5.srl,s.srl,"
'            msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch , s.yearcode, s.Type, s.Prefix, s.party, s1.unit, s.docdate"
'
'            msqlstr = " from stock S "
'            msqlstr = msqlstr + " Left outer join stock M on S.Branch = M.branch And S.Batch = m.Batch And m.Type = 'MAJ' And M.Qty>0"
'            msqlstr = msqlstr + " Left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
'            msqlstr = msqlstr + " Left Outer Join Stock M1 on S1.Branch = m1.Branch And S1.Batch = M1.Batch And m1.Qty<0 And m.YearCode=m1.YearCode And M.Type=m1.Type And m.Prefix = m1.Prefix And m.Srl = m1.srl"
'            msqlstr = msqlstr + " Left outer join stock s2 on s.branch=s2.branch and SubString((s.narr),35,33) = s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
'            msqlstr = msqlstr + " Left Outer Join Stock M2 on S2.Branch = m2.Branch And S2.Batch = M2.Batch And m2.Qty<0 And m.YearCode=m2.YearCode And M.Type=m2.Type And m.Prefix = m2.Prefix And m.Srl = m2.srl"
'            msqlstr = msqlstr + " Left outer join stock s3 on s.branch=s3.branch and SubString((s.narr),69,33) = s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
'            msqlstr = msqlstr + " Left Outer Join Stock M3 on S3.Branch = m3.Branch And S3.Batch = M3.Batch And m3.Qty<0 And m.YearCode=m3.YearCode And M.Type=m3.Type And m.Prefix = m3.Prefix And m.Srl = m3.srl"
'            msqlstr = msqlstr + " Left outer join stock s4 on s.branch=s4.branch and SubString((s.narr),103,33) = s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
'            msqlstr = msqlstr + " Left Outer Join Stock M4 on S4.Branch = m4.Branch And S4.Batch = M4.Batch And m4.Qty<0 And m.YearCode=m4.YearCode And M.Type=m4.Type And m.Prefix = m4.Prefix And m.Srl = m4.srl"
'            msqlstr = msqlstr + " Left outer join stock s5 on s.branch=s5.branch and SubString((s.narr),137,33) = s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
'            msqlstr = msqlstr + " Left Outer Join Stock M5 on S5.Branch = m5.Branch And S5.Batch = M5.Batch And m5.Qty<0 And m.YearCode=m5.YearCode And M.Type=m5.Type And m.Prefix = m5.Prefix And m.Srl = m5.srl"
'            msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
'            msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s1.qty,s2.qty,s3.qty,s4.qty,s5.qty,s1.srl,s2.srl,s3.srl,s4.srl,s5.srl,s.srl,"
'            msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch ,"
'            msqlstr = msqlstr + " s.yearcode , s.Type, s.Prefix, s.party, s1.unit, s.docdate"
            
            msqlstr = " from stock S "
            msqlstr = msqlstr + " Left outer join stock M on S.Branch = M.branch And S.Batch = m.Batch And m.Type = 'MAJ' And M.Qty>0"
            msqlstr = msqlstr + " Left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M1 on S1.Branch = m1.Branch And S1.Batch = M1.Batch And m1.Qty<0 And m.YearCode=m1.YearCode And M.Type=m1.Type And m.Prefix = m1.Prefix And m.Srl = m1.srl"
            msqlstr = msqlstr + " Left outer join stock s2 on s.branch=s2.branch and SubString((s.narr),35,33) = s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M2 on S2.Branch = m2.Branch And S2.Batch = M2.Batch And m2.Qty<0 And m.YearCode=m2.YearCode And M.Type=m2.Type And m.Prefix = m2.Prefix And m.Srl = m2.srl"
            msqlstr = msqlstr + " Left outer join stock s3 on s.branch=s3.branch and SubString((s.narr),69,33) = s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M3 on S3.Branch = m3.Branch And S3.Batch = M3.Batch And m3.Qty<0 And m.YearCode=m3.YearCode And M.Type=m3.Type And m.Prefix = m3.Prefix And m.Srl = m3.srl"
            msqlstr = msqlstr + " Left outer join stock s4 on s.branch=s4.branch and SubString((s.narr),103,33) = s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M4 on S4.Branch = m4.Branch And S4.Batch = M4.Batch And m4.Qty<0 And m.YearCode=m4.YearCode And M.Type=m4.Type And m.Prefix = m4.Prefix And m.Srl = m4.srl"
            msqlstr = msqlstr + " Left outer join stock s5 on s.branch=s5.branch and SubString((s.narr),137,33) = s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M5 on S5.Branch = m5.Branch And S5.Batch = M5.Batch And m5.Qty<0 And m.YearCode=m5.YearCode And M.Type=m5.Type And m.Prefix = m5.Prefix And m.Srl = m5.srl"
            msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
            msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s.srl,"
            msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch ,"
            msqlstr = msqlstr + " s.yearcode , s.Type, s.Prefix, s.party, s1.unit, s.docdate,s1.Batch,s1.Branch ,s2.Batch,s2.Branch ,s3.Batch,s3.Branch ,s4.Batch,s4.Branch,s5.Batch,s5.Branch "
            
            Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
        End If
    Else
        If rsDocDesign.EOF = False Then
            msqlstr = " from stock"
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
            msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
            msqlstr = msqlstr + " left outer join addonIS on AddonIS.Branch = Stock.Branch And addonIS.yearcode=stock.yearcode and addonIs.type=stock.type and addonIS.prefix=stock.prefix and addonIS.srl=stock.srl"
            msqlstr = msqlstr + " left outer join [Addon@D] on Stock.Branch = Addon@D.Branch ANd [addon@D].yearcode+[addon@D].type+[addon@D].prefix+Addon@D.SNo+[addon@D].Srl = Stock.YearCode+Stock.Type+Stock.prefix+Stock.Sno+Stock.Srl "
            msqlstr = msqlstr + " where Stock.Branch = '" + gBranch + "' And stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' And Stock.Qty>0 order by stock.sno"
            Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
        End If
    End If
    rsDocDesign.Close
    
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If gType = "ISU" Then
        If rsDocDesign.EOF = False Then
'            msqlstr = " from stock S "
'            msqlstr = msqlstr + " left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
'            msqlstr = msqlstr + " left outer join stock s2 on s.branch=s2.branch and substring(cast(s.narr as varchar(68)),35,33)=s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
'            msqlstr = msqlstr + " left outer join stock s3 on s.branch=s3.branch and substring(cast(s.narr as varchar(101)),69,33)=s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
'            msqlstr = msqlstr + " left outer join stock s4 on s.branch=s4.branch and substring(cast(s.narr as varchar(136)),103,33)=s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
'            msqlstr = msqlstr + " left outer join stock s5 on s.branch=s5.branch and substring(cast(s.narr as varchar(172)),137,33)=s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
'            msqlstr = msqlstr + " left outer join Stock m1 on s1.branch=m1.branch and s1.batch=m1.batch and m1.type='MAJ' and m1.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m2 on s2.branch=m2.branch and s2.batch=m2.batch and m2.type='MAJ' and m2.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m3 on s3.branch=m3.branch and s3.batch=m3.batch and m3.type='MAJ' and m3.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m4 on s4.branch=m4.branch and s4.batch=m4.batch and m4.type='MAJ' and m4.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m5 on s5.branch=m5.branch and s5.batch=m5.batch and m5.type='MAJ' and m5.qty<0"
'            msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
'            msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s1.qty,s2.qty,s3.qty,s4.qty,s5.qty,s1.srl,s2.srl,s3.srl,s4.srl,s5.srl,s.srl,"
'            msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch , s.yearcode, s.Type, s.Prefix, s.party, s1.unit, s.docdate"
'            Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
            
            msqlstr = " from stock S "
            msqlstr = msqlstr + " Left outer join stock M on S.Branch = M.branch And S.Batch = m.Batch And m.Type = 'MAJ' And M.Qty>0"
            msqlstr = msqlstr + " Left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M1 on S1.Branch = m1.Branch And S1.Batch = M1.Batch And m1.Qty<0 And m.YearCode=m1.YearCode And M.Type=m1.Type And m.Prefix = m1.Prefix And m.Srl = m1.srl"
            msqlstr = msqlstr + " Left outer join stock s2 on s.branch=s2.branch and SubString((s.narr),35,33) = s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M2 on S2.Branch = m2.Branch And S2.Batch = M2.Batch And m2.Qty<0 And m.YearCode=m2.YearCode And M.Type=m2.Type And m.Prefix = m2.Prefix And m.Srl = m2.srl"
            msqlstr = msqlstr + " Left outer join stock s3 on s.branch=s3.branch and SubString((s.narr),69,33) = s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M3 on S3.Branch = m3.Branch And S3.Batch = M3.Batch And m3.Qty<0 And m.YearCode=m3.YearCode And M.Type=m3.Type And m.Prefix = m3.Prefix And m.Srl = m3.srl"
            msqlstr = msqlstr + " Left outer join stock s4 on s.branch=s4.branch and SubString((s.narr),103,33) = s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M4 on S4.Branch = m4.Branch And S4.Batch = M4.Batch And m4.Qty<0 And m.YearCode=m4.YearCode And M.Type=m4.Type And m.Prefix = m4.Prefix And m.Srl = m4.srl"
            msqlstr = msqlstr + " Left outer join stock s5 on s.branch=s5.branch and SubString((s.narr),137,33) = s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M5 on S5.Branch = m5.Branch And S5.Batch = M5.Batch And m5.Qty<0 And m.YearCode=m5.YearCode And M.Type=m5.Type And m.Prefix = m5.Prefix And m.Srl = m5.srl"
            msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
            msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s.srl,"
            msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch ,"
            msqlstr = msqlstr + " s.yearcode , s.Type, s.Prefix, s.party, s1.unit, s.docdate,s1.Batch,s1.Branch ,s2.Batch,s2.Branch ,s3.Batch,s3.Branch ,s4.Batch,s4.Branch,s5.Batch,s5.Branch "
        End If
    Else
        If rsDocDesign.EOF = False Then
            msqlstr = " from stock"
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
            msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
            msqlstr = msqlstr + " left outer join addonIS on AddonIS.Branch = Stock.Branch And addonIs.yearcode=stock.yearcode and addonIs.type=stock.type and addonIs.prefix=stock.prefix and addonIs.srl=stock.srl"
            msqlstr = msqlstr + " left outer join [Addon@D] on Stock.Branch = Addon@D.Branch ANd [addon@D].yearcode+[addon@D].type+[addon@D].prefix+Addon@D.SNo+[addon@D].Srl = Stock.YearCode+Stock.Type+Stock.prefix+Stock.Sno+Stock.Srl "
            msqlstr = msqlstr + " where Stock.Branch = '" + gBranch + "' And stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
            Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
        End If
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
        rsData.Open "select * from stock where Stock.Branch = '" + gBranch + "' And yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        If gType = "ISU" Then
            rsData.Open "select * from stock where Stock.Branch = '" + gBranch + "' And  yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' And Stock.Qty<0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
        Else
            rsData.Open "select * from stock where Stock.Branch = '" + gBranch + "' And  yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' And Stock.Qty>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
        End If
    End If
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
            If gType = "ISU" Then
'                msqlstr = " from stock S "
'                msqlstr = msqlstr + " left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
'                msqlstr = msqlstr + " left outer join stock s2 on s.branch=s2.branch and substring(cast(s.narr as varchar(68)),35,33)=s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
'                msqlstr = msqlstr + " left outer join stock s3 on s.branch=s3.branch and substring(cast(s.narr as varchar(101)),69,33)=s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
'                msqlstr = msqlstr + " left outer join stock s4 on s.branch=s4.branch and substring(cast(s.narr as varchar(136)),103,33)=s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
'                msqlstr = msqlstr + " left outer join stock s5 on s.branch=s5.branch and substring(cast(s.narr as varchar(172)),137,33)=s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
'                msqlstr = msqlstr + " left outer join Stock m1 on s1.branch=m1.branch and s1.batch=m1.batch and m1.type='MAJ' and m1.qty<0"
'                msqlstr = msqlstr + " left outer join Stock m2 on s2.branch=m2.branch and s2.batch=m2.batch and m2.type='MAJ' and m2.qty<0"
'                msqlstr = msqlstr + " left outer join Stock m3 on s3.branch=m3.branch and s3.batch=m3.batch and m3.type='MAJ' and m3.qty<0"
'                msqlstr = msqlstr + " left outer join Stock m4 on s4.branch=m4.branch and s4.batch=m4.batch and m4.type='MAJ' and m4.qty<0"
'                msqlstr = msqlstr + " left outer join Stock m5 on s5.branch=m5.branch and s5.batch=m5.batch and m5.type='MAJ' and m5.qty<0"
'                msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
'                msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s1.qty,s2.qty,s3.qty,s4.qty,s5.qty,s1.srl,s2.srl,s3.srl,s4.srl,s5.srl,s.srl,"
'                msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch , s.yearcode, s.Type, s.Prefix, s.party, s1.unit, s.docdate"
                    
                    msqlstr = " from stock S "
                    msqlstr = msqlstr + " Left outer join stock M on S.Branch = M.branch And S.Batch = m.Batch And m.Type = 'MAJ' And M.Qty>0"
                    msqlstr = msqlstr + " Left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
                    msqlstr = msqlstr + " Left Outer Join Stock M1 on S1.Branch = m1.Branch And S1.Batch = M1.Batch And m1.Qty<0 And m.YearCode=m1.YearCode And M.Type=m1.Type And m.Prefix = m1.Prefix And m.Srl = m1.srl"
                    msqlstr = msqlstr + " Left outer join stock s2 on s.branch=s2.branch and SubString((s.narr),35,33) = s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
                    msqlstr = msqlstr + " Left Outer Join Stock M2 on S2.Branch = m2.Branch And S2.Batch = M2.Batch And m2.Qty<0 And m.YearCode=m2.YearCode And M.Type=m2.Type And m.Prefix = m2.Prefix And m.Srl = m2.srl"
                    msqlstr = msqlstr + " Left outer join stock s3 on s.branch=s3.branch and SubString((s.narr),69,33) = s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
                    msqlstr = msqlstr + " Left Outer Join Stock M3 on S3.Branch = m3.Branch And S3.Batch = M3.Batch And m3.Qty<0 And m.YearCode=m3.YearCode And M.Type=m3.Type And m.Prefix = m3.Prefix And m.Srl = m3.srl"
                    msqlstr = msqlstr + " Left outer join stock s4 on s.branch=s4.branch and SubString((s.narr),103,33) = s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
                    msqlstr = msqlstr + " Left Outer Join Stock M4 on S4.Branch = m4.Branch And S4.Batch = M4.Batch And m4.Qty<0 And m.YearCode=m4.YearCode And M.Type=m4.Type And m.Prefix = m4.Prefix And m.Srl = m4.srl"
                    msqlstr = msqlstr + " Left outer join stock s5 on s.branch=s5.branch and SubString((s.narr),137,33) = s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
                    msqlstr = msqlstr + " Left Outer Join Stock M5 on S5.Branch = m5.Branch And S5.Batch = M5.Batch And m5.Qty<0 And m.YearCode=m5.YearCode And M.Type=m5.Type And m.Prefix = m5.Prefix And m.Srl = m5.srl"
                    msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
                    msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s.srl,"
                    msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch ,"
                    msqlstr = msqlstr + " s.yearcode , s.Type, s.Prefix, s.party, s1.unit, s.docdate,s1.Batch,s1.Branch ,s2.Batch,s2.Branch ,s3.Batch,s3.Branch ,s4.Batch,s4.Branch,s5.Batch,s5.Branch "
            
            Else
                msqlstr = " from stock"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
                msqlstr = msqlstr + " left outer join [addonIs] on Stock.Branch = AddonIS.Branch ANd [addonIs].yearcode+[addonIs].type+[addonIs].prefix+[addonIs].Srl='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + "'"
                msqlstr = msqlstr + " left outer join [Addon@D] on Stock.Branch = Addon@D.Branch ANd [addon@D].yearcode+[addon@D].type+[addon@D].prefix+Addon@D.SNo+[addon@D].Srl = Stock.YearCode+Stock.Type+Stock.prefix+Stock.Sno+Stock.Srl "
                msqlstr = msqlstr + " where  Stock.Branch = '" + gBranch + "' And stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "'  order by stock.sno"
            End If
                
            'If (mtop + mBodyTop) >= mBodyBottom Then
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                'rsDocDesign1.Close
                mtop = 0
                PageBreak xdesignname, xYearCode, xtype, xPrefix, xsrl
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                If gType = "ISU" Then
'                    msqlstr = " from stock S "
'                    msqlstr = msqlstr + " left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
'                    msqlstr = msqlstr + " left outer join stock s2 on s.branch=s2.branch and substring(cast(s.narr as varchar(68)),35,33)=s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
'                    msqlstr = msqlstr + " left outer join stock s3 on s.branch=s3.branch and substring(cast(s.narr as varchar(101)),69,33)=s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
'                    msqlstr = msqlstr + " left outer join stock s4 on s.branch=s4.branch and substring(cast(s.narr as varchar(136)),103,33)=s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
'                    msqlstr = msqlstr + " left outer join stock s5 on s.branch=s5.branch and substring(cast(s.narr as varchar(172)),137,33)=s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
'                    msqlstr = msqlstr + " left outer join Stock m1 on s1.branch=m1.branch and s1.batch=m1.batch and m1.type='MAJ' and m1.qty<0"
'                    msqlstr = msqlstr + " left outer join Stock m2 on s2.branch=m2.branch and s2.batch=m2.batch and m2.type='MAJ' and m2.qty<0"
'                    msqlstr = msqlstr + " left outer join Stock m3 on s3.branch=m3.branch and s3.batch=m3.batch and m3.type='MAJ' and m3.qty<0"
'                    msqlstr = msqlstr + " left outer join Stock m4 on s4.branch=m4.branch and s4.batch=m4.batch and m4.type='MAJ' and m4.qty<0"
'                    msqlstr = msqlstr + " left outer join Stock m5 on s5.branch=m5.branch and s5.batch=m5.batch and m5.type='MAJ' and m5.qty<0"
'                    msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
'                    msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s1.qty,s2.qty,s3.qty,s4.qty,s5.qty,s1.srl,s2.srl,s3.srl,s4.srl,s5.srl,s.srl,"
'                    msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch , s.yearcode, s.Type, s.Prefix, s.party, s1.unit, s.docdate"

                    msqlstr = " from stock S "
                    msqlstr = msqlstr + " Left outer join stock M on S.Branch = M.branch And S.Batch = m.Batch And m.Type = 'MAJ' And M.Qty>0"
                    msqlstr = msqlstr + " Left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
                    msqlstr = msqlstr + " Left Outer Join Stock M1 on S1.Branch = m1.Branch And S1.Batch = M1.Batch And m1.Qty<0 And m.YearCode=m1.YearCode And M.Type=m1.Type And m.Prefix = m1.Prefix And m.Srl = m1.srl"
                    msqlstr = msqlstr + " Left outer join stock s2 on s.branch=s2.branch and SubString((s.narr),35,33) = s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
                    msqlstr = msqlstr + " Left Outer Join Stock M2 on S2.Branch = m2.Branch And S2.Batch = M2.Batch And m2.Qty<0 And m.YearCode=m2.YearCode And M.Type=m2.Type And m.Prefix = m2.Prefix And m.Srl = m2.srl"
                    msqlstr = msqlstr + " Left outer join stock s3 on s.branch=s3.branch and SubString((s.narr),69,33) = s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
                    msqlstr = msqlstr + " Left Outer Join Stock M3 on S3.Branch = m3.Branch And S3.Batch = M3.Batch And m3.Qty<0 And m.YearCode=m3.YearCode And M.Type=m3.Type And m.Prefix = m3.Prefix And m.Srl = m3.srl"
                    msqlstr = msqlstr + " Left outer join stock s4 on s.branch=s4.branch and SubString((s.narr),103,33) = s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
                    msqlstr = msqlstr + " Left Outer Join Stock M4 on S4.Branch = m4.Branch And S4.Batch = M4.Batch And m4.Qty<0 And m.YearCode=m4.YearCode And M.Type=m4.Type And m.Prefix = m4.Prefix And m.Srl = m4.srl"
                    msqlstr = msqlstr + " Left outer join stock s5 on s.branch=s5.branch and SubString((s.narr),137,33) = s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
                    msqlstr = msqlstr + " Left Outer Join Stock M5 on S5.Branch = m5.Branch And S5.Batch = M5.Batch And m5.Qty<0 And m.YearCode=m5.YearCode And M.Type=m5.Type And m.Prefix = m5.Prefix And m.Srl = m5.srl"
                    msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
                    msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s.srl,"
                    msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch ,"
                    msqlstr = msqlstr + " s.yearcode , s.Type, s.Prefix, s.party, s1.unit, s.docdate,s1.Batch,s1.Branch ,s2.Batch,s2.Branch ,s3.Batch,s3.Branch ,s4.Batch,s4.Branch,s5.Batch,s5.Branch "
                    
                Else
                    msqlstr = " from stock"
                    msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
                    msqlstr = msqlstr + " left outer join [addonIs] on Stock.Branch = AddonIS.Branch ANd  [addonIs].yearcode='" + rsData.Fields("YearCode") + "' And[addonis].type='" + rsData.Fields("Type") + "' And [addonIs].prefix='" + rsData.Fields("Prefix") + "' And [addoniS].Srl='" + rsData.Fields("Srl") + "'"
                    msqlstr = msqlstr + " left outer join [Addon@D] on Stock.Branch = Addon@D.Branch ANd [addon@D].yearcode+[addon@D].type+[addon@D].prefix+Addon@D.SNo+[addon@D].Srl = Stock.YearCode+Stock.Type+Stock.prefix+Stock.Sno+Stock.Srl "
                    msqlstr = msqlstr + " where  Stock.Branch = '" + gBranch + "' And stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "' order by stock.sno"
                End If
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
        If gType = "ISU" Then
'            msqlstr = " from stock S "
'            msqlstr = msqlstr + " left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
'            msqlstr = msqlstr + " left outer join stock s2 on s.branch=s2.branch and substring(cast(s.narr as varchar(68)),35,33)=s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
'            msqlstr = msqlstr + " left outer join stock s3 on s.branch=s3.branch and substring(cast(s.narr as varchar(101)),69,33)=s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
'            msqlstr = msqlstr + " left outer join stock s4 on s.branch=s4.branch and substring(cast(s.narr as varchar(136)),103,33)=s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
'            msqlstr = msqlstr + " left outer join stock s5 on s.branch=s5.branch and substring(cast(s.narr as varchar(172)),137,33)=s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
'            msqlstr = msqlstr + " left outer join Stock m1 on s1.branch=m1.branch and s1.batch=m1.batch and m1.type='MAJ' and m1.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m2 on s2.branch=m2.branch and s2.batch=m2.batch and m2.type='MAJ' and m2.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m3 on s3.branch=m3.branch and s3.batch=m3.batch and m3.type='MAJ' and m3.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m4 on s4.branch=m4.branch and s4.batch=m4.batch and m4.type='MAJ' and m4.qty<0"
'            msqlstr = msqlstr + " left outer join Stock m5 on s5.branch=m5.branch and s5.batch=m5.batch and m5.type='MAJ' and m5.qty<0"
'            msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
'            msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s1.qty,s2.qty,s3.qty,s4.qty,s5.qty,s1.srl,s2.srl,s3.srl,s4.srl,s5.srl,s.srl,"
'            msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch , s.yearcode, s.Type, s.Prefix, s.party, s1.unit, s.docdate"
            
            msqlstr = " from stock S "
            msqlstr = msqlstr + " Left outer join stock M on S.Branch = M.branch And S.Batch = m.Batch And m.Type = 'MAJ' And M.Qty>0"
            msqlstr = msqlstr + " Left outer join stock s1 on s.branch=s1.branch and left(cast(s.narr as varchar(33)),33)=s1.yearcode+s1.type+s1.prefix+s1.sno+s1.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M1 on S1.Branch = m1.Branch And S1.Batch = M1.Batch And m1.Qty<0 And m.YearCode=m1.YearCode And M.Type=m1.Type And m.Prefix = m1.Prefix And m.Srl = m1.srl"
            msqlstr = msqlstr + " Left outer join stock s2 on s.branch=s2.branch and SubString((s.narr),35,33) = s2.yearcode+s2.type+s2.prefix+s2.sno+s2.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M2 on S2.Branch = m2.Branch And S2.Batch = M2.Batch And m2.Qty<0 And m.YearCode=m2.YearCode And M.Type=m2.Type And m.Prefix = m2.Prefix And m.Srl = m2.srl"
            msqlstr = msqlstr + " Left outer join stock s3 on s.branch=s3.branch and SubString((s.narr),69,33) = s3.yearcode+s3.type+s3.prefix+s3.sno+s3.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M3 on S3.Branch = m3.Branch And S3.Batch = M3.Batch And m3.Qty<0 And m.YearCode=m3.YearCode And M.Type=m3.Type And m.Prefix = m3.Prefix And m.Srl = m3.srl"
            msqlstr = msqlstr + " Left outer join stock s4 on s.branch=s4.branch and SubString((s.narr),103,33) = s4.yearcode+s4.type+s4.prefix+s4.sno+s4.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M4 on S4.Branch = m4.Branch And S4.Batch = M4.Batch And m4.Qty<0 And m.YearCode=m4.YearCode And M.Type=m4.Type And m.Prefix = m4.Prefix And m.Srl = m4.srl"
            msqlstr = msqlstr + " Left outer join stock s5 on s.branch=s5.branch and SubString((s.narr),137,33) = s5.yearcode+s5.type+s5.prefix+s5.sno+s5.srl"
            msqlstr = msqlstr + " Left Outer Join Stock M5 on S5.Branch = m5.Branch And S5.Batch = M5.Batch And m5.Qty<0 And m.YearCode=m5.YearCode And M.Type=m5.Type And m.Prefix = m5.Prefix And m.Srl = m5.srl"
            msqlstr = msqlstr + " where s.branch='" + gBranch + "' and s.yearcode='" + xYearCode + "' and s.type='" + xtype + "' and s.srl='" + xsrl + "' and s.qty<0"
            msqlstr = msqlstr + " group by s.code,s1.code,s2.code,s3.code,s4.code,s5.code,s.unit,s.qty,s1.qty,s2.qty,s3.qty,s4.qty,s5.qty,s1.srl,s2.srl,s3.srl,s4.srl,s5.srl,s.srl,"
            msqlstr = msqlstr + " s1.chlnnumber,s2.chlnnumber,s3.chlnnumber,s4.chlnnumber,s5.chlnnumber,s1.chlndate,s2.chlndate,s3.chlndate,s4.chlndate,s5.chlndate,s.branch ,"
            msqlstr = msqlstr + " s.yearcode , s.Type, s.Prefix, s.party, s1.unit, s.docdate,s1.Batch,s1.Branch ,s2.Batch,s2.Branch ,s3.Batch,s3.Branch ,s4.Batch,s4.Branch,s5.Batch,s5.Branch "
        Else
            msqlstr = " from stock"
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
            msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
            msqlstr = msqlstr + " left outer join addonIs on Stock.Branch = AddonIS.Branch ANd addonIs.yearcode=stock.yearcode and addonIs.type=stock.type and addonIs.prefix=stock.prefix and addonIs.srl=stock.srl"
            msqlstr = msqlstr + " left outer join [Addon@D] on Stock.Branch = Addon@D.Branch ANd [addon@D].yearcode+[addon@D].type+[addon@D].prefix+Addon@D.SNo+[addon@D].Srl = Stock.YearCode+Stock.Type+Stock.prefix+Stock.Sno+Stock.Srl "
            msqlstr = msqlstr + " Where Stock.Branch = '" + gBranch + "' And stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        End If
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

Private Sub DeleteTransaction()
    Dim mDeleans As Integer, mRs As New ADODB.Recordset, mRs1 As New ADODB.Recordset, sUpdate As String
    mDeleans = MsgBox("Are you sure to Delete", vbYesNo)
    If mDeleans = vbYes Then
    'Changes Made By Ritesh on 10-Jun-2012
        'msqlstr = "(Select Cast(Stock.Narr as Varchar(33)) as Narr,Sum(Qty) as Qty From Stock Where "
        'msqlstr = msqlstr + " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "' And Qty<0 Group By Cast(Narr as Varchar(33)))"
        'mRs.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
        'If mRs.EOF <> True Then
        '    mRs.MoveFirst
        '    Do While mRs.EOF <> True
        '    Dim mQty As String
        '        mQty = Val(mRs!Qty * -1)
        '       ' mNarr = mRs!Narr
        '        CnnDatabase.Execute "Update Stock set Pending = Pending - IsNull((Select sum(Qty) from Stock a where Cast(Narr as Varchar(33)) =  '" + mRs!Narr + "'),0) Where SubType ='IS' and YearCode+Type+Prefix+Sno+Srl =  '" + mRs!Narr + "'"
        '        mRs.MoveNext
        '    Loop
        'End If
        'mRs.Close
        
        If gSubtype = "FS" Then
                OpenRsView mRs, "Stock", "Branch='" + gBranch + "' And Yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'  Group BY Cast(Narr as Varchar(33)),Code", "", "Sum(Abs(Qty)) as Qty,Cast(Narr as Varchar(33)) as Narr,Code"
                'OpenRsChange rs, mTempStock, "Qty<0"
                'OpenRsChange mRs1, mTempStock, "Qty>0"
                 If mRs.EOF = False Then
                    mRs.MoveFirst
                    Do While mRs.EOF = False
                        Dim mpending As String, mIssue As String, ccode As String
                        mpending = Val(mRs!Qty)
                        mIssue = mRs!Narr
                        ccode = mRs!Code
                        If gSubtype = "FS" Then
                            CnnDatabase.Execute "Update Stock Set Pending = abs(Pending) + cast('" + mpending + "' as Float)  Where Branch='" + gBranch + "' and  Yearcode+Type+Prefix+Sno+Srl = '" + mIssue + "' And Code = '" + ccode + "'", adOpenDynamic, adLockReadOnly
                        End If
                        mRs.MoveNext
                    Loop
                End If
           mRs.Close
        End If
        
        DeleteData "Stock", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "StockExcise", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "StockQc", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "Addon@D", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "HPCRLabour", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "AddonFS", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
       ' DeleteData "AddonIS", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
       ' DeleteData "Stock", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='ICJ' and prefix='" + gPrefix + "' and srl='" + gSrl + "' "
       ' DeleteData "Purchase", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='ICJ' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
'        If gType = "ISU" Then
'            DeleteData "AddonOC", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and type='OCJ' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
'            DeleteData "Sales", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and type='OCJ' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
'            DeleteData "Stock", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and type='OCJ' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
'            DeleteData "Addon@D", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='ISU' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
'        End If
'
'
'
'        If gType = "ISU" Then
'                OpenRsView mRs1, "Stock", "Branch='" + gBranch + "' And Yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'  And Qty>0 "
'                'OpenRsChange rs, mTempStock, "Qty<0"
'                'OpenRsChange mRs1, mTempStock, "Qty>0"
'                 If mRs1.EOF = False Then
'                    mRs1.MoveFirst
'                    Do While mRs1.EOF = False
'                        Dim mpending1 As String, mIssue1 As String, ccode1 As String
'                        mIssue1 = mRs1!OrdNumber
'                        ccode1 = mRs1!Code
'                        mpending1 = Val(mRs1!Qty)
'                        If gSubtype = "IS" Then
'                            CnnDatabase.Execute "Update ordersstk Set Pending = Pending + cast('" + mpending1 + "' as Float)  Where Branch='" + gBranch + "' And Yearcode+Type+Prefix+Sno+Srl = '" + mIssue1 + "' And Code = '" + ccode1 + "' and Qty>0", adOpenDynamic, adLockReadOnly
'                        End If
'                        mRs1.MoveNext
'                    Loop
'                End If
'           mRs1.Close
'        End If
'
'        If gType <> "ISU" And mOrdNumber <> "" Then
'        Dim mUpdate As New ADODB.Recordset
'            OpenRsChange mUpdate, "Stock", "Branch='" + gBranch + "' and OrdNumber in (" + mOrdNumber + ") and SubType = '" + gSubtype + "' Group By OrdNumber ", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
'            If mUpdate.EOF = False Then
'              mUpdate.MoveFirst
'              Do While mUpdate.EOF <> True
'                    Dim Oqty As String
'                    Oqty = Val(mUpdate!Qty)
'                    CnnDatabase.Execute "Update OrdersStk Set Pending = QTy - " + Oqty + " Where Branch='" + gBranch + "' And  Yearcode+Type+PRefix+Sno+srl = '" + mUpdate!OrdNumber + "'"
'                    mUpdate.MoveNext
'              Loop
'            End If
'            mUpdate.Close
'        End If
   End If
    cmdexit_Click
End Sub

Private Function ParikhSaveData() As Boolean
    ParikhSaveData = False
    Dim mTouchValue As String, mTouchdate As String, mTime As String
    Dim mdec As Integer, mdec2 As Integer, rsTrans As New ADODB.Recordset
    
    'If txtParentBatch.text <> "" Then
        Dim mStore As String, mCode As String, mAllocStr As String
        mAllocStr = ""
        mStore = ""
        mCode = ""
        rsTrans.CursorLocation = adUseClient
        'rsTrans.Open "Select * from Stock where YearCode='" + Left(txtParentBatch.text, 11) + "' And Branch='" + gBranch + "' And Type='" + Mid(txtParentBatch.text, 12, 3) + "' And Prefix='" + Mid(txtParentBatch.text, 15, 8) + "' And Sno='" + Mid(txtParentBatch.text, 23, 5) + "' And Srl='" + Right(txtParentBatch.text, 6) + "' and Qty>0", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        If rsTrans.EOF = False Then
            mStore = rsTrans!Store
            mCode = rsTrans!Code
            For i = 0 To rsTrans.Fields.Count - 1
                If UCase(Left(rsTrans.Fields(i).Name, 1)) = "X" Then
                    mAllocStr = mAllocStr + " And " + rsTrans.Fields(i).Name + "='" + rsTrans.Fields(i).Value + "'"
                End If
            Next
        End If
        rsTrans.Close
        If mCode <> "" Then
            If GetStock(mCode, "", mStore, mAllocStr, TxtWoNumber.text) < TxtQty.text Then
                MsgBox gUser + ", Selected parent item's stock goes negative(-) in store. Can't save.", vbOKOnly + vbInformation
                Exit Function
            End If
        End If
    'End If
    
    mdec = Val(FindValue("select NoOfDecimal from unitmaster where ShortName='" + lblunit.Caption + "'"))
    mdec2 = Val(FindValue("select NoOfDecimal from unitmaster where ShortName='" + cmbunit2.text + "'"))
    
    If EntryMode = "ADD" Then
        mYearCode = gYearcode
        mprefix = getprefix("M", DateDoc.mDocDate)
        txtsrl.text = FindDocno("select isnull(max(srl),'') as srl from stock where yearcode='" + mYearCode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
        msrl = txtsrl.text
    End If
    
    Me.MousePointer = vbHourglass
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select getdate() as touchdate", CnnDatabase, adOpenStatic, adLockReadOnly
    mTouchdate = Format(rsStock.Fields("touchdate"), "dd/mm/yyyy")
    mTouchValue = Format(rsStock.Fields("touchdate"), "hh:mm:ss")
    mTouchValue = Mid(mTouchdate, 7, 4) + Mid(mTouchdate, 4, 2) + Mid(mTouchdate, 1, 2) + Mid(mTouchValue, 1, 2) + Mid(mTouchValue, 4, 2)
    mTouchdate = rsStock.Fields("touchdate")
    rsStock.Close
        
    Dim mDate As String
    mDate = Format(DateDoc.mDocDate, "mm/dd/yyyy")
    
    mBatch = ""
    If optmfg.Value = True Then
        mBatch = CStr(Val(FindValue("Select IsNull(MAX(CAST(Batch AS Integer)),0) from Stock where  Branch='" + gBranch + "' And Qty>0 and Notinstock=0 and Ltrim(Rtrim(Batch))<>''")) + 1)
        If mBatch = "" Then mBatch = mBatch = CStr(Val(FindValue("Select IsNull(MAX(CAST(Batch AS Integer)),0) from Stock where  Branch='" + gBranch + "' And Qty>0 and Notinstock=0 and Ltrim(Rtrim(Batch))<>''")) + 1)
    End If
    
    CnnDatabase.BeginTrans
    
    If gEntrymode = "Edit" Then
        DeleteData "Stock", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' And type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "StockQc", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' And type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "Addon@D", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' And type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "HPCRLabour", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' And type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
        DeleteData "AddonMP", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' And type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    End If
    
    OpenRsAdd rsStock, "Stock", ""
    With rsStock
        .AddNew
        Call NullValueChange(rsStock)
        !Yearcode = gYearcode
        !MainType = "IV"
        !SubType = "MP"
        !Type = mtype
        !Prefix = mprefix
        !srl = msrl
        !Branch = gBranch
        !sno = txtsno.text
        !Code = cmbItemCode.text
        !Docdate = DateDoc.mDocDate
        !notinstock = 0
        !QcDone = 1
        '!wt = Val(txtCoreWeight.text)
        If mQcCheck = True And mQcRequire = True Then
            !QcRequire = 1
            !QcDone = 1
            !notinstock = 1
        End If
        !CurrName = "INR"
        !CurrRate = 1
        'If optmfg.Value = True Or optwastage.Value = True Then
         '   !Qty = Round(txtqty.text, mdec)
         '   !ActualQty = Round(txtqty.text, mdec)
        'Else
          '  !Qty = Round(txtqty.text * -1, mdec)
        'End If
        !Qty2 = Round(txtqty2.text, mdec2)
        !Unit = lblunit.Caption
        !PerUnit = lblunit.Caption
        !WasteFlag = ""
        !Rate = txtrate.text
        !Amt = txtamt.text
        !UnitRate = Val(txtrate.text)
        !Shift = Val(cmbshift.text)
        !rateper = txtper.text
        
        !Store = IIf(mGodown <> "", mGodown, "000001")
        !Narr = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
        !zQty = Trim(Str(Val(TxtQty.text)))
        !mfgdate = datemfg.mDocDate
        !ExpDate = dateexpiry.mDocDate
        !chlndate = DateChln.mDocDate
        !Taxable = txtamt.text
        !acceptedqty = TxtQty.text
        !Pending = 0
        !Qty2 = Val(txtqty2.text)
        !Authorise = "A01"
        !AuthIds = gUser
        !prodate = DateDoc.mDocDate
        !HWSerial = gHWSerial
        !HWSerial2 = gHWSerial2
        !Cancelled = 0
        !FirstSNo = IIf(mRowSel = 1, 1, 0)
        !reasoncode = mreason
        '!processcode = cmbProcess.text
        !EmpID = mLabour
        !Machine = cmbprodmachine.text
        !Wonumber = IIf(txtprodwonumber.text <> "", txtprodwonumber.text, "")
        !EnteredBy = gUser
        !ChlnNumber = TxtSlipNO.text
        Call allocation.SaveData(rsStock)
        If optmfg.Value = True Then
            !Batch = mBatch
        Else
            !Batch = txtbatch.text
        End If
        !TouchValue = mTouchValue
        '!QtyEqsn = ""
        .Update
        
        'Consumption Entry Add on 26-11-2009
        rsTrans.CursorLocation = adUseClient
        'rsTrans.Open "Select * from Stock where YearCode='" + Left(txtParentBatch.text, 11) + "' And Branch='" + gBranch + "' And Type='" + Mid(txtParentBatch.text, 12, 3) + "' And Prefix='" + Mid(txtParentBatch.text, 15, 8) + "' And Sno='" + Mid(txtParentBatch.text, 23, 5) + "' And Srl='" + Right(txtParentBatch.text, 6) + "' and Qty>0", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        If rsTrans.EOF = False Then
            mSno = FindSno(txtsno.text)
            .AddNew
            Call NullValueChange(rsStock)
            !Yearcode = gYearcode
            !MainType = "IV"
            !SubType = "MP"
            !Type = mtype
            !Prefix = mprefix
            !srl = msrl
            !Branch = gBranch
            !sno = mSno
            !Code = rsTrans!Code
            !Docdate = DateDoc.mDocDate
            !notinstock = 0
            !wt = 0
            !QcRequire = 0
            !QcDone = 1
            !notinstock = 0
            !CurrName = "INR"
            !CurrRate = 1
            !Qty = Round(TxtQty.text * -1, mdec)
            !Qty2 = Round(txtqty2.text * -1, mdec2)
            !Unit = rsTrans!Unit
            !PerUnit = rsTrans!PerUnit
            !WasteFlag = ""
            !Rate = rsTrans!Rate
            !Amt = rsTrans!Rate * !Qty
            !UnitRate = rsTrans!UnitRate
            !Shift = Val(cmbshift.text)
            !rateper = rsTrans!rateper
            !Store = IIf(mGodown <> "", mGodown, "000001")
            !Narr = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
            !zQty = Trim(Str(Val(TxtQty.text)))
            !mfgdate = datemfg.mDocDate
            !ExpDate = dateexpiry.mDocDate
            !chlndate = DateChln.mDocDate
            !Taxable = !Amt
            !acceptedqty = Abs(!Qty)
            !Pending = 0
            !Qty2 = Abs(!Qty)
            !Authorise = "A01"
            !AuthIds = gUser
            !prodate = DateDoc.mDocDate
            !HWSerial = gHWSerial
            !HWSerial2 = gHWSerial2
            !Cancelled = 0
            !FirstSNo = 0
            !reasoncode = ""
            '!processcode = cmbProcess.text
            !EmpID = mLabour
            !Machine = cmbprodmachine.text
            !Wonumber = IIf(txtprodwonumber.text <> "", txtprodwonumber.text, "")
            !EnteredBy = gUser
           ' !chlnnumber = txtParentBatch.text
            For i = 0 To rsStock.Fields.Count - 1
                If Left(UCase(rsStock.Fields(i).Name), 1) = "X" Then
                    rsStock.Fields(i).Value = rsTrans.Fields(rsStock.Fields(i).Name).Value
                End If
            Next
            !Batch = rsTrans!Batch
            !TouchValue = mTouchValue
            rsTrans!Pending = rsTrans!Pending - Abs(!Qty)
            .Update
            rsTrans.Update
        End If
        rsTrans.Close
    End With
    rsStock.Close
    
    'Pending Qty. update in mother roll's parent document
    'CnnDatabase.Execute "Update Stock set Pending=Pending-" + CStr(Val(txtqty.text)) + " where YearCode='" + Left(txtParentBatch.text, 11) + "' And Branch='" + gBranch + "' And Type='" + Mid(txtParentBatch.text, 12, 3) + "' And Prefix='" + Mid(txtParentBatch.text, 15, 8) + "' And Sno='" + Mid(txtParentBatch.text, 23, 5) + "' And Srl='" + Right(txtParentBatch.text, 6) + "'"
    
    'HPCRLabour
    Dim rslabour As New ADODB.Recordset
    OpenRsAdd rslabour, "HPCRLabour", ""
    
    rslabour.AddNew
    Call NullValueChange(rslabour)
    rslabour!Branch = gBranch
    rslabour!Shift = Val(cmbshift.text)
    rslabour!EmpID = mLabour
    rslabour!Machine = mMachine
    rslabour!Authorise = "A00"
    rslabour!TouchValue = mTouchValue
    rslabour!Docdate = DateDoc.mDocDate
    rslabour!Desgn = ""
    rslabour!Rate = txtrate.text
    rslabour!AuthIds = gUser
    rslabour!Mould = ""
    rslabour!Code = cmbItemCode.text
    rslabour!Yearcode = gYearcode
    rslabour!HWSerial = gHWSerial
    rslabour!srl = msrl
    rslabour!Type = mtype
    rslabour!Prefix = mprefix
    rslabour!SrlInStock = ""
    rslabour!Qty = TxtQty.text
    rslabour!sno = txtsno.text
    rslabour!Store = mGodown
    rslabour!HWSerial2 = gHWSerial2
    rslabour!MCSerial = msrl
    rslabour!FirstSNo = 1
    rslabour!ProcessCode = mProcess
    rslabour!QtyEqsn = ""
    rslabour!EnteredBy = gUser
    rslabour.Update
    
    Dim rsqc As New ADODB.Recordset
    OpenRsAdd rsqc, "stockqc", ""
    If mQcRequire And mQcCheck And optmfg.Value = True Then
        rsqc.AddNew
        Call NullValueChange(rsqc)
        rsqc!qtysno = 1
        rsqc!Yearcode = gYearcode
        rsqc!sno = mSno
        rsqc!Docdate = DateDoc.mDocDate
        rsqc!Qty = TxtQty.text
        rsqc!qtytype = "A"
        rsqc!Store = ""
        rsqc!SubType = "MP"
        rsqc!Prefix = mprefix
        rsqc!Branch = gBranch
        rsqc!Qty2 = txtqty2.text
        rsqc!reason = ""
        'rsqc!authorised = rsstock!authorised
        rsqc!selfcertified = 0
        rsqc!srl = msrl
        rsqc!Type = mtype
        rsqc!Code = cmbItemCode.text
        rsqc!MainType = "IV"
        rsqc!TouchValue = mTouchValue
        rsqc!AuthIds = gUser
        rsqc!qcnarr = ""
        rsqc!HWSerial = gHWSerial
        rsqc!HWSerial2 = gHWSerial2
        rsqc!Wonumber = TxtWoNumber.text
        rsqc!factor = 0
        'For i = 0 To rsqc.Fields.Count - 1
        '    If Mid(rsqc.Fields(i), 1, 1) = "X" Then rsqc.Fields(i) = rsStock.Fields(rsqc.Fields(i))
        'Next
        rsqc!FirstSNo = 1
        rsqc!QtyEqsn = ""
        rsqc!Unit = lblunit.Caption
        rsqc!Unit2 = ""
        rsqc!Batch = mBatch
        rsqc!EnteredBy = gUser
        rsqc.Update
    End If
    
    'Addon Update
    Me.MousePointer = vbDefault
    
    'AuditTrail
    OpenRsAdd rsStock, "", "select * from " + gnTfatSet + ".dbo.AuditTrail where 1=2"
    With rsStock
        .AddNew
        NullValueChange rsStock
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
        !Opmode = Mid(EntryMode, 1, 1)
        '!party = mPartyCode
        !OptionName = lblheading.Caption
        !WorkStation = "MFGENTRY"
        !Authorise = "A00"
        !AuthIds = gUser
        !HWSerial = gHWSerial
        .Update
        .Close
    End With
    
    FrmItemAddon.SaveData gYearcode, "IM", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    FrmAddon.SaveData gYearcode, "IM", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    
    CnnDatabase.CommitTrans
    frameproduct.Visible = False
    
    ParikhSaveData = True
    
    If EntryMode = "Edit" Then
        cmdexit_Click
    Else
        DeleteData mTempStock, ""
        DeleteData mTempAlloc, ""
        
        gridproduct.Rows = 1
        gridproduct.Rows = 2
        gridproduct.FixedRows = 1
        
        'If txtParentBatch.text <> "" Then txtParentBatch.ToolTipText = Val(FindValue("Select IsNull(Pending,0) from Stock where YearCode='" + Left(txtParentBatch.text, 11) + "' And Branch='" + gBranch + "' And Type='" + Mid(txtParentBatch.text, 12, 3) + "' And Prefix='" + Mid(txtParentBatch.text, 15, 8) + "' And Sno='" + Mid(txtParentBatch.text, 23, 5) + "' And Srl='" + Right(txtParentBatch.text, 6) + "'"))
        
        DeleteData mTempItemAddon, ""
    End If
End Function

Private Sub AutoTransferSave()
    '100001^2000*GTG~20000#"
    'Store^Qty*TrType~Qty2#
    
    Dim rsStk As New ADODB.Recordset, rsTrans As New ADODB.Recordset
    OpenRsView rsStk, "Stock", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + mprefix + "' and Srl='" + msrl + "' and CharIndex('~',QtyEqsn)<>0 And Qty>0  order by Sno"
    If rsStk.EOF = True Then
        rsStk.Close
        Exit Sub
    Else
        Dim mStore As String, mQty As Currency, mgType As String, mgPrefix As String, mgSrl As String, mStr As String, i As Integer, mArr() As String, mtable As String, mqty2 As Double, mNetQty As Double
        mtable = TempFileGetName()
        CnnDatabase.Execute "Create Table " + mtable + " (Code Varchar(35),Store Varchar(6),Batch Varchar(30),Qty Money,Qty2 Money,Type Varchar(3),Sno Varchar(5),FromStore varchar(6),Srl Varchar(15),Unit Varchar(15),Unit2 Varchar(15))"
        rsStk.MoveFirst
        Do While rsStk.EOF = False
            mNetQty = 0
            If InStr(rsStk!QtyEqsn, "~") <> 0 Then
                mArr() = Split(rsStk!QtyEqsn, "~")
                
                For i = 0 To UBound(mArr())
                    If Trim(mArr(i)) <> "" Then
                        mStr = Trim(mArr(i))
                        mStore = Mid(mStr, 1, 6)
                        mgType = Right(mStr, 3)
                        mStr = Mid(mStr, 8)
                        mQty = Mid(mStr, 1, InStr(mStr, "*") - 1)
                        mStr = "Insert Into " + mtable _
                            & " (Code,Store,Batch,Qty,Type,Srl,Sno,FromStore,Qty2,Unit,Unit2)" _
                            & " Values (" _
                            & "'" + rsStk!Code + "'," _
                            & "'" + mStore + "'," _
                            & "'" + rsStk!Batch + "'," _
                            & "" + CStr(mQty) + "," _
                            & "'" + mgType + "'," _
                            & "''," _
                            & "'" + rsStk!sno + "'," _
                            & "'" + rsStk!Store + "',"
                        If rsStk!Qty2 <> 0 Then
                            mQty = Round(mQty * rsStk!Qty2 / rsStk!Qty, 3)
                            mStr = mStr + CStr(mQty) + ","
                        Else
                            mStr = mStr + "0,"
                        End If
                        mStr = mStr + "'" + rsStk!Unit + "','" + rsStk!Unit2 + "')"
                        CnnDatabase.Execute mStr
                        mNetQty = mNetQty + mQty
                    End If
                Next
            End If
            
            'Change BY Ritesh on 11-Apr-2011
            'If mNetQty > rsStock!Qty Then
            If mNetQty > rsStk!Qty Then
                MsgBox "Auto transfer qty. not allowed more than manufacturing qty.", vbOKOnly + vbCritical
                rsStk.Close
                Exit Sub
            End If
            
            rsStk.MoveNext
        Loop
    End If
    
    'Update Srl in temp table
    OpenRsView rsTrans, "", , "Select Type,Store from " + mtable + " group by Type,Store order by Type,Store"
    If rsTrans.EOF = False Then
        rsTrans.MoveFirst
        Do While rsTrans.EOF = False
            If rsTrans!Type <> "" Then
                mgSrl = FindDocno("select isnull(max(srl),'') as srl from " + mtable + " where Branch='" + gBranch + "' And  type='" + rsTrans!Type + "'")
                If Val(mgSrl) <= 1 Then mgSrl = FindDocno("select isnull(max(srl),'') as srl from stock where Branch='" + gBranch + "' And  yearcode='" + mYearCode + "' and type='" + rsTrans!Type + "' and prefix='" + Space(8) + "'")
                CnnDatabase.Execute "Update " + mtable + " Set Srl='" + mgSrl + "' where Branch='" + gBranch + "' And  Type='" + rsTrans!Type + "' and Store='" + rsTrans!Store + "'"
            End If
            rsTrans.MoveNext
        Loop
    End If
    rsTrans.Close
    
    CnnDatabase.BeginTrans
    
    Dim rsGTN As New ADODB.Recordset, n As Integer, Y As Integer
    OpenRsView rsGTN, mtable, , "select Srl,code,store,batch,sum(qty) as qty,type,sno,fromstore,sum(Qty2) as Qty2 From " + mtable + " group by Srl,code,store,batch,type,sno,fromstore order by type,srl"
    If rsGTN.EOF = False Then
        OpenRsAdd rsTrans, "Stock", ""
        rsGTN.MoveFirst
        mSno = ""
        mgType = rsGTN!Type
        Do While rsGTN.EOF = False
            If rsGTN!Type <> mgType Then
                mSno = ""
                mgType = rsGTN!Type
            End If
            
            For i = 1 To 2
                mSno = PAD(CStr(Val(mSno) + 1), 5, "0")
                rsStk.MoveFirst
                rsStk.Find ("Sno='" + rsGTN!sno + "'")
                
                If rsStk.EOF = False Then
                
                    rsTrans.AddNew
                    Call NullValueChange(rsTrans)
                    rsTrans!Docdate = rsStk!Docdate
                    rsTrans!Yearcode = gYearcode
                    rsTrans!MainType = "IV"
                    rsTrans!SubType = "GT"
                    rsTrans!Type = rsGTN!Type
                    rsTrans!Prefix = Space(8)
                    rsTrans!srl = rsGTN!srl
                    rsTrans!Branch = gBranch
                    rsTrans!Code = rsGTN!Code
                    rsTrans!Shift = rsStk!Shift
                    rsTrans!CurrName = "INR"
                    rsTrans!CurrRate = 1
                    rsTrans!sno = mSno
                    If i = 1 Then
                        rsTrans!Party = rsGTN!Store
                        rsTrans!Store = rsGTN!FromStore
                        rsTrans!Qty = Abs(rsGTN!Qty) * -1
                        rsTrans!Qty2 = Abs(rsGTN!Qty2) * -1
                        rsTrans!agreementnumber = "{"
                    Else
                        rsTrans!Party = rsGTN!FromStore
                        rsTrans!Store = rsGTN!Store
                        rsTrans!Qty = Abs(rsGTN!Qty)
                        rsTrans!Qty2 = Abs(rsGTN!Qty2)
                    End If
                    rsTrans!Pending = Abs(rsGTN!Qty)
                    rsTrans!Unit = rsStk!Unit
                    rsTrans!Unit2 = rsStk!Unit2
                    rsTrans!PerUnit = rsStk!PerUnit
                    rsTrans!notinstock = 0
                    rsTrans!zQty = CStr(rsTrans!Qty)
                    rsTrans!Batch = rsGTN!Batch
                    rsTrans!mfgdate = rsStk!mfgdate
                    rsTrans!ExpDate = rsStk!ExpDate
                    rsTrans!chlndate = rsStk!chlndate
                    rsTrans!Authorise = rsStk!Authorise
                    rsTrans!AuthIds = rsStk!AuthIds
                    rsTrans!prodate = DateDoc.mDocDate
                    rsTrans!HWSerial = gHWSerial
                    rsTrans!HWSerial2 = gHWSerial2
                    rsTrans!Cancelled = 0
                    rsTrans!FirstSNo = 0
                    rsTrans!Wonumber = rsStk!Wonumber
                    rsTrans!QcDone = 1
                    rsTrans!IssueNo = rsStk!Yearcode + rsStk!Type + rsStk!Prefix + rsStk!sno + rsStk!srl
                    rsTrans!TouchValue = rsStk!TouchValue
                    For n = 0 To rsTrans.Fields.Count - 1
                        If UCase(Left(rsTrans.Fields(n).Name, 1)) = "X" Then
                            For Y = 0 To rsStk.Fields.Count - 1
                                If rsTrans.Fields(n).Name = rsStk.Fields(Y).Name Then
                                    rsTrans.Fields(n).Value = rsStk.Fields(Y).Value
                                End If
                            Next
                        End If
                    Next
                    rsTrans.Update
                End If
            Next
            
            rsGTN.MoveNext
        Loop
        rsTrans.Close
    End If
    rsGTN.Close
    rsStk.Close
    
    CnnDatabase.CommitTrans
    
    'ParikhBarCodePrint
    PostSaveQuery mYearCode, gBranch, mgType, mgPrefix, mgSrl
End Sub

Private Function CheckMfgRatio() As Boolean
    'Type C10 --> for Consumption checking   M10--> for manufacturing Entry
    
    Dim mRatioType As String, mRatio As Currency, mMaxRatio As Currency
    Dim mMfgQty As Currency, mConsumeQty As Currency
    CheckMfgRatio = True
    mRatioType = ReadFile(App.Path + "\TfatMfgRatio.Inf", "")
    
    If mRatioType = "" Then
        CheckMfgRatio = True
        Exit Function
    End If
    
    If (Left(mRatioType, 1) <> "C" Or Left(mRatioType, 1) <> "M") And InStr(mRatioType, "-") <> 0 Then
        mRatio = Val(Mid(mRatioType, 2, InStr(mRatioType, "-") - 1))
        mMaxRatio = Val(Mid(mRatioType, InStr(mRatioType, "-") + 1, Len(mRatioType)))
        mRatioType = Left(mRatioType, 1)
        
        mMfgQty = FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")
        
        'Changed on 14-10-2010 for Parikh set remark in below mconsum = findvalue
        'Consumption qty. should be validate Solid % ration in Ink,adhasive
        'e.g. ink item consume 150 kgs. but solid ration defined as 70% in itemmaster addon
        'than actual consumption of ink is 105 kgs.
        'mConsumeQty = FindValue("Select IsNull(Sum(Abs(Qty)),0) from " + mTempStock + " where Qty<0")
        
        mConsumeQty = 0
        Dim rsStk As New ADODB.Recordset, mSolidPercent As Currency
        OpenRsView rsStk, "", , "Select S.Code,Abs(S.Qty) as Qty,IsNull(A.F021,'') as Solid From " + mTempStock + " S Left outer Join Addon@P A on A.Code=S.Code Where S.Qty<0"
        If rsStk.EOF = False Then
            rsStk.MoveFirst
            Do While rsStk.EOF = False
                If Val(rsStk!Solid) <> 0 Then
                    mConsumeQty = mConsumeQty + (Val(rsStk!Solid) * rsStk!Qty / 100)
                    
                Else
                    mConsumeQty = mConsumeQty + rsStk!Qty
                End If
                rsStk.MoveNext
            Loop
        End If
        rsStk.Close
        
        If mMfgQty = 0 Then
            MsgBox "Manufacturing Quantity Not Entered ", vbOKOnly + vbInformation
            CheckMfgRatio = False
            Exit Function
        End If
        
        'If mConsumeQty = 0 Then
        '    MsgBox "Consumption Quantity Not Entered ", vbOKOnly + vbInformation
        '    CheckMfgRatio = False
        '    Exit Function
        'End If
        
        If mRatioType = "M" Then
            If ((mMfgQty - mConsumeQty) < 0 And Abs(mMfgQty - mConsumeQty) > Round((mMfgQty * mMaxRatio / 100), 3)) Or (mMfgQty - mConsumeQty) > Round((mMfgQty * mRatio / 100), 3) Then
                MsgBox "Consume Qty. Not Match With Ratio. Cant't Accept", vbOKOnly + vbInformation
                CheckMfgRatio = False
                Exit Function
            End If
        End If
        If mRatioType = "C" Then
            'Changed By Ritesh 25-03-2011
            'If ((mConsumeQty - mMfgQty) And Abs(mMfgQty - mConsumeQty) > Round((mConsumeQty * mMaxRatio / 100), 3)) Or (mConsumeQty - mMfgQty) > Round((mConsumeQty * mRatio / 100), 3) Then
            If ((mConsumeQty - mMfgQty) And Abs(mMfgQty - mConsumeQty) < Round((mConsumeQty * mMaxRatio / 100), 3)) Or (mConsumeQty - mMfgQty) > Round((mConsumeQty * mRatio / 100), 3) Then
                MsgBox "Manufacturing Qty. Not Match With Ratio . Cant't Accept", vbOKOnly + vbInformation
                CheckMfgRatio = False
                Exit Function
            End If
        End If
    End If
End Function
Private Function PageBreak(xdesignname As String, xYearCode As String, xtype As String, xPrefix As String, xsrl As String)
    multiplepage = True
    lastpage = False
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmp on addonmp.yearcode=stock.yearcode and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where  Stock.Branch='" + gBranch + "' And stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.NewPage
    pageno = pageno + 1
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmp on addonmp.yearcode=stock.yearcode and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where stock.Branch='" + gBranch + "' And  stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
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
        msqlstr = msqlstr + " left outer join addonmp on addonmp.yearcode=stock.yearcode and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where  stock.Branch='" + gBranch + "' And stock.yearcode='" + xYearCode + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Function

Private Sub txtwonumber_Validate(Cancel As Boolean)
    mFinishItem = FindValue("Select IsNull(Code,'') From WorkOrder where YearCode+Type+Prefix+Srl='" + TxtWoNumber.text + "' And Branch='" + gBranch + "'")
End Sub

Private Function billamtcalc()
    
End Function



