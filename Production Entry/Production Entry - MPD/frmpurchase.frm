VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmpurchase 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Goods Received Note Entry"
   ClientHeight    =   12900
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   17910
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   12900
   ScaleMode       =   0  'User
   ScaleWidth      =   18027.88
   ShowInTaskbar   =   0   'False
   Begin VB.Frame frameproduct 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   7215
      Left            =   9360
      TabIndex        =   55
      Top             =   1080
      Visible         =   0   'False
      Width           =   10455
      Begin VB.PictureBox datemfg 
         Height          =   375
         Left            =   8520
         ScaleHeight     =   315
         ScaleWidth      =   1635
         TabIndex        =   117
         Top             =   5100
         Width           =   1695
      End
      Begin VB.TextBox txtpendingqty 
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
         Height          =   375
         Left            =   9120
         TabIndex        =   89
         Text            =   "Text12"
         Top             =   3000
         Width           =   1095
      End
      Begin VB.TextBox txtordqty 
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
         Height          =   375
         Left            =   9120
         TabIndex        =   88
         Text            =   "Text11"
         Top             =   2520
         Width           =   1095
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
         Left            =   2040
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   87
         Tag             =   "PROD"
         Text            =   "frmpurchase.frx":0000
         Top             =   5640
         Width           =   5415
      End
      Begin VB.TextBox txtprodamt 
         Alignment       =   1  'Right Justify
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
         Height          =   325
         Left            =   2040
         TabIndex        =   86
         Tag             =   "PROD"
         Text            =   "Text24"
         Top             =   4560
         Width           =   1695
      End
      Begin VB.TextBox txtdiscnet 
         Alignment       =   1  'Right Justify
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
         Left            =   8640
         TabIndex        =   85
         Tag             =   "PROD"
         Text            =   "Text23"
         Top             =   4080
         Width           =   1575
      End
      Begin VB.TextBox txtdiscamt 
         Alignment       =   1  'Right Justify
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
         TabIndex        =   84
         Tag             =   "PROD"
         Text            =   "Text22"
         Top             =   4080
         Width           =   1215
      End
      Begin VB.TextBox txtdisc 
         Alignment       =   1  'Right Justify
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
         Left            =   2040
         TabIndex        =   83
         Tag             =   "PROD"
         Text            =   "Text21"
         Top             =   4080
         Width           =   1335
      End
      Begin VB.TextBox txtrateper 
         Alignment       =   1  'Right Justify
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
         TabIndex        =   82
         Tag             =   "PROD"
         Text            =   "Text20"
         Top             =   3600
         Width           =   1215
      End
      Begin VB.TextBox txtrate 
         Alignment       =   1  'Right Justify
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
         Left            =   2040
         TabIndex        =   81
         Tag             =   "PROD"
         Text            =   "Text19"
         Top             =   3600
         Width           =   1335
      End
      Begin VB.CheckBox chkactrateon 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   7680
         TabIndex        =   80
         Top             =   3000
         Visible         =   0   'False
         Width           =   195
      End
      Begin VB.CheckBox chkrateon 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   7680
         TabIndex        =   79
         Top             =   2600
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txtqty1 
         Alignment       =   1  'Right Justify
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
         Left            =   5520
         TabIndex        =   78
         Tag             =   "PROD"
         Text            =   "Text18"
         Top             =   2520
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtactqty1 
         Alignment       =   1  'Right Justify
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
         Left            =   5520
         TabIndex        =   77
         Tag             =   "PROD"
         Text            =   "Text17"
         Top             =   3000
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtactfactor 
         Alignment       =   1  'Right Justify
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
         Left            =   4320
         TabIndex        =   76
         Tag             =   "PROD"
         Text            =   "Text14"
         Top             =   3000
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtactqty 
         Alignment       =   1  'Right Justify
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
         Left            =   2040
         TabIndex        =   75
         Tag             =   "PROD"
         Text            =   "Text13"
         Top             =   3000
         Width           =   1335
      End
      Begin VB.TextBox txtfactor 
         Alignment       =   1  'Right Justify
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
         Left            =   4320
         TabIndex        =   74
         Tag             =   "PROD"
         Text            =   "Text12"
         Top             =   2520
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtqty 
         Alignment       =   1  'Right Justify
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
         Height          =   325
         Left            =   2040
         TabIndex        =   73
         Tag             =   "PROD"
         Text            =   "Text11"
         Top             =   2520
         Width           =   1335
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
         Left            =   2040
         Sorted          =   -1  'True
         TabIndex        =   72
         Tag             =   "PROD"
         Top             =   1320
         Width           =   5415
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
         Left            =   2040
         Sorted          =   -1  'True
         TabIndex        =   71
         Tag             =   "PROD"
         Top             =   840
         Width           =   2655
      End
      Begin VB.ComboBox cmballocation 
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
         Left            =   8400
         TabIndex        =   70
         Tag             =   "PROD"
         Top             =   1080
         Visible         =   0   'False
         Width           =   1500
      End
      Begin VB.CommandButton cmdaccept 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Accept"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   7920
         Picture         =   "frmpurchase.frx":0007
         Style           =   1  'Graphical
         TabIndex        =   69
         Tag             =   "PROD"
         Top             =   6480
         Width           =   975
      End
      Begin VB.CommandButton cmddiscard 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Discard"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   9120
         Picture         =   "frmpurchase.frx":0449
         Style           =   1  'Graphical
         TabIndex        =   68
         Tag             =   "PROD"
         Top             =   6480
         Width           =   975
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
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   67
         Tag             =   "PROD"
         Top             =   1920
         Width           =   5295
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
         Left            =   2040
         TabIndex        =   66
         Tag             =   "PROD"
         Top             =   240
         Width           =   735
      End
      Begin VB.CommandButton cmdprodaddon 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Add&on Field"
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
         TabIndex        =   65
         Tag             =   "PROD"
         Top             =   6480
         Width           =   1335
      End
      Begin VB.CommandButton cmdcarry 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Carry On This Item"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   6600
         Style           =   1  'Graphical
         TabIndex        =   64
         Tag             =   "PROD"
         Top             =   6480
         Width           =   1095
      End
      Begin VB.TextBox txtordnumber 
         Height          =   375
         Left            =   9120
         TabIndex        =   63
         Top             =   3000
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtamt 
         Alignment       =   1  'Right Justify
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
         Left            =   8640
         TabIndex        =   62
         Tag             =   "PROD"
         Text            =   "Text1"
         Top             =   3600
         Width           =   1575
      End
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
         Height          =   360
         Left            =   2040
         TabIndex        =   61
         Tag             =   "PROD"
         Text            =   "Text1"
         Top             =   5100
         Width           =   1695
      End
      Begin VB.TextBox txtmrp 
         Alignment       =   1  'Right Justify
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
         TabIndex        =   60
         Tag             =   "PROD"
         Text            =   "Text2"
         Top             =   5100
         Width           =   1215
      End
      Begin VB.Frame framerepeat 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   2040
         TabIndex        =   57
         Top             =   6480
         Visible         =   0   'False
         Width           =   2055
         Begin VB.TextBox txtrecord 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   325
            Left            =   1440
            TabIndex        =   58
            Top             =   80
            Width           =   495
         End
         Begin VB.Label Label39 
            BackStyle       =   0  'Transparent
            Caption         =   "No. of Record"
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
            TabIndex        =   59
            Top             =   120
            Width           =   1215
         End
         Begin VB.Shape Shape3 
            Height          =   495
            Left            =   0
            Top             =   0
            Width           =   2055
         End
      End
      Begin VB.CommandButton cmdrepeation 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Item Repeat in Next (n) Record"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   4560
         Style           =   1  'Graphical
         TabIndex        =   56
         Tag             =   "PROD"
         Top             =   6480
         Width           =   1815
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridallocation 
         Height          =   1695
         Left            =   7680
         TabIndex        =   90
         Tag             =   "PROD"
         Top             =   600
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   2990
         _Version        =   393216
         BackColor       =   16777215
         FixedRows       =   0
         RowHeightMin    =   350
         BackColorFixed  =   14737632
         BackColorBkg    =   16777215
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
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label Label31 
         BackStyle       =   0  'Transparent
         Caption         =   "Pending"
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
         Left            =   8160
         TabIndex        =   116
         Top             =   3000
         Width           =   855
      End
      Begin VB.Label Label30 
         BackStyle       =   0  'Transparent
         Caption         =   "Ord.Qty."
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
         Left            =   8160
         TabIndex        =   115
         Top             =   2520
         Width           =   855
      End
      Begin VB.Label Label29 
         BackStyle       =   0  'Transparent
         Caption         =   "Narration"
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
         TabIndex        =   114
         Top             =   5640
         Width           =   1695
      End
      Begin VB.Label lblactunit1 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6840
         TabIndex        =   113
         Top             =   3000
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblunit1 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6840
         TabIndex        =   112
         Top             =   2520
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblactunit 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3480
         TabIndex        =   111
         Top             =   3000
         Width           =   615
      End
      Begin VB.Label lblunit 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3480
         TabIndex        =   110
         Top             =   2520
         Width           =   615
      End
      Begin VB.Line Line9 
         X1              =   0
         X2              =   10440
         Y1              =   5000
         Y2              =   5000
      End
      Begin VB.Label Label28 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Value"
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
         TabIndex        =   109
         Top             =   4560
         Width           =   1695
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Net Discount"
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
         Left            =   7080
         TabIndex        =   108
         Top             =   4080
         Width           =   1575
      End
      Begin VB.Label Label26 
         BackStyle       =   0  'Transparent
         Caption         =   "Disc. Amt."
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
         Left            =   4080
         TabIndex        =   107
         Top             =   4080
         Width           =   1095
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "Disc. %"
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
         TabIndex        =   106
         Top             =   4080
         Width           =   855
      End
      Begin VB.Line Line8 
         X1              =   0
         X2              =   11295
         Y1              =   3480
         Y2              =   3480
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Rate"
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
         TabIndex        =   105
         Top             =   3600
         Width           =   1815
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Actual Recvd."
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
         TabIndex        =   104
         Top             =   3000
         Width           =   1935
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "Per"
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
         Left            =   4080
         TabIndex        =   103
         Top             =   3600
         Width           =   855
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "Qty."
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
         TabIndex        =   102
         Top             =   2520
         Width           =   1335
      End
      Begin VB.Line Line7 
         X1              =   0
         X2              =   10440
         Y1              =   2400
         Y2              =   2400
      End
      Begin VB.Line Line6 
         X1              =   0
         X2              =   10440
         Y1              =   6360
         Y2              =   6360
      End
      Begin VB.Label Label19 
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
         TabIndex        =   101
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Store"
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
         TabIndex        =   100
         Top             =   1920
         Width           =   1695
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Name"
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
         TabIndex        =   99
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Code"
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
         TabIndex        =   98
         Top             =   840
         Width           =   1575
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H00E0E0E0&
         Height          =   7215
         Left            =   0
         Top             =   0
         Width           =   10455
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "Sno."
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
         TabIndex        =   97
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbloperator 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Height          =   350
         Left            =   5160
         TabIndex        =   96
         Top             =   2520
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lblactoperator 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Height          =   345
         Left            =   5160
         TabIndex        =   95
         Top             =   3000
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label Label32 
         BackStyle       =   0  'Transparent
         Caption         =   "Amount"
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
         Left            =   7080
         TabIndex        =   94
         Top             =   3600
         Width           =   1215
      End
      Begin VB.Line Line11 
         X1              =   0
         X2              =   10440
         Y1              =   5520
         Y2              =   5520
      End
      Begin VB.Label Label33 
         BackStyle       =   0  'Transparent
         Caption         =   "Batch No."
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
         TabIndex        =   93
         Top             =   5100
         Width           =   1455
      End
      Begin VB.Label Label34 
         BackStyle       =   0  'Transparent
         Caption         =   "M.R.P."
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
         Left            =   4080
         TabIndex        =   92
         Top             =   5100
         Width           =   1575
      End
      Begin VB.Label Label35 
         BackStyle       =   0  'Transparent
         Caption         =   "Mfg.Date"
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
         Left            =   7200
         TabIndex        =   91
         Top             =   5100
         Width           =   1095
      End
   End
   Begin VB.ComboBox cmbtaxcode 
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
      Left            =   7920
      Style           =   2  'Dropdown List
      TabIndex        =   54
      Top             =   5760
      Width           =   975
   End
   Begin VB.PictureBox docno 
      Height          =   2175
      Left            =   14640
      ScaleHeight     =   2115
      ScaleWidth      =   2955
      TabIndex        =   53
      Top             =   10080
      Visible         =   0   'False
      Width           =   3015
   End
   Begin VB.PictureBox addon 
      Height          =   5055
      Left            =   720
      ScaleHeight     =   4995
      ScaleWidth      =   7875
      TabIndex        =   52
      Top             =   10680
      Visible         =   0   'False
      Width           =   7935
   End
   Begin VB.PictureBox excise 
      Height          =   6615
      Left            =   6120
      ScaleHeight     =   6555
      ScaleWidth      =   9315
      TabIndex        =   51
      Top             =   9000
      Visible         =   0   'False
      Width           =   9375
   End
   Begin VB.PictureBox prodaddon 
      Height          =   5055
      Left            =   13680
      ScaleHeight     =   4995
      ScaleWidth      =   7875
      TabIndex        =   50
      Top             =   10440
      Visible         =   0   'False
      Width           =   7935
   End
   Begin VB.TextBox txtexciseamt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3240
      TabIndex        =   49
      Tag             =   "EXCISE"
      Top             =   7320
      Width           =   1575
   End
   Begin VB.TextBox txtnarr 
      Height          =   735
      Left            =   600
      TabIndex        =   47
      Text            =   "Text1"
      Top             =   9960
      Width           =   3615
   End
   Begin VB.TextBox txtcrperiod 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   12000
      TabIndex        =   46
      Text            =   "Text1"
      Top             =   1200
      Width           =   615
   End
   Begin VB.CommandButton cmdexcise 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Excise Detail"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   5040
      Style           =   1  'Graphical
      TabIndex        =   42
      Top             =   8040
      Width           =   735
   End
   Begin VB.TextBox txtroundoff 
      Height          =   285
      Left            =   7080
      TabIndex        =   41
      Top             =   7440
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtamt1 
      Alignment       =   1  'Right Justify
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
      Left            =   3120
      TabIndex        =   40
      Text            =   "Text1"
      Top             =   5880
      Width           =   1695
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
      TabIndex        =   38
      Top             =   5160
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
      TabIndex        =   37
      Top             =   5160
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
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   5160
      Width           =   1095
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "E&xit"
      DownPicture     =   "frmpurchase.frx":0653
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   8520
      Picture         =   "frmpurchase.frx":0B37
      Style           =   1  'Graphical
      TabIndex        =   35
      Tag             =   "SAVE"
      ToolTipText     =   "Exit "
      Top             =   8040
      Width           =   735
   End
   Begin VB.CommandButton cmdsave 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   6120
      Picture         =   "frmpurchase.frx":10B3
      Style           =   1  'Graphical
      TabIndex        =   34
      Tag             =   "SAVE"
      Top             =   8040
      Width           =   735
   End
   Begin VB.CommandButton cmdcancel 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   7320
      Picture         =   "frmpurchase.frx":14F5
      Style           =   1  'Graphical
      TabIndex        =   33
      Tag             =   "SAVE"
      Top             =   8040
      Width           =   735
   End
   Begin VB.CommandButton cmdaddon 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Addon"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   8040
      Width           =   735
   End
   Begin VB.CommandButton cmdpickorder 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Pick From Order"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   3960
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   8040
      Width           =   735
   End
   Begin VB.TextBox txtbillamt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   325
      Left            =   11040
      TabIndex        =   29
      Text            =   "Text10"
      Top             =   7440
      Width           =   1575
   End
   Begin VB.TextBox txtaddtax 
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
      Height          =   325
      Left            =   7920
      TabIndex        =   28
      Text            =   "Text9"
      Top             =   6960
      Width           =   1575
   End
   Begin VB.TextBox txttax 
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
      Height          =   325
      Left            =   7920
      TabIndex        =   27
      Text            =   "Text8"
      Top             =   6600
      Width           =   1575
   End
   Begin VB.TextBox txtsurcharge 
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
      Height          =   325
      Left            =   11040
      TabIndex        =   26
      Text            =   "Text7"
      Top             =   6240
      Width           =   1575
   End
   Begin VB.TextBox txtcess 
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
      Height          =   325
      Left            =   11040
      TabIndex        =   25
      Text            =   "Text6"
      Top             =   6600
      Width           =   1575
   End
   Begin VB.TextBox txtaddtax2 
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
      Height          =   325
      Left            =   11040
      TabIndex        =   24
      Text            =   "Text5"
      Top             =   6960
      Width           =   1575
   End
   Begin VB.TextBox txttaxable 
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
      Height          =   325
      Left            =   7920
      TabIndex        =   23
      Text            =   "Text4"
      Top             =   6240
      Width           =   1575
   End
   Begin VB.ComboBox cmbtaxname 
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
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   21
      Top             =   5760
      Width           =   3495
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridprod 
      Height          =   3255
      Left            =   360
      TabIndex        =   14
      Top             =   1800
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   5741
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
   Begin VB.TextBox txtchlnnumber 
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
      Left            =   5640
      TabIndex        =   13
      Text            =   "Text3"
      Top             =   1200
      Width           =   1335
   End
   Begin VB.PictureBox datechallan 
      Height          =   375
      Left            =   8160
      ScaleHeight     =   315
      ScaleWidth      =   1635
      TabIndex        =   12
      Top             =   1200
      Width           =   1695
   End
   Begin VB.ComboBox cmbexciseper 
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
      ItemData        =   "frmpurchase.frx":16FF
      Left            =   5640
      List            =   "frmpurchase.frx":170C
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   720
      Width           =   1335
   End
   Begin VB.ComboBox cmbparty 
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
      Left            =   5640
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   240
      Width           =   6975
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
      Height          =   375
      Left            =   2160
      TabIndex        =   9
      Text            =   "Text2"
      Top             =   1200
      Width           =   1575
   End
   Begin VB.TextBox txtlastsrl 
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
      Left            =   2160
      TabIndex        =   8
      Top             =   720
      Width           =   1575
   End
   Begin VB.PictureBox datedoc 
      Height          =   375
      Left            =   2160
      ScaleHeight     =   315
      ScaleWidth      =   1635
      TabIndex        =   7
      Top             =   240
      Width           =   1695
   End
   Begin VB.Label Label38 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Amount"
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
      TabIndex        =   48
      Top             =   7320
      Width           =   1695
   End
   Begin VB.Label Label37 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Cr.Period"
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
      Left            =   10800
      TabIndex        =   45
      Top             =   1200
      Width           =   1095
   End
   Begin VB.Label lblqty 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   11640
      TabIndex        =   44
      Top             =   5280
      Width           =   855
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Total Qty."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   10320
      TabIndex        =   43
      Top             =   5280
      Width           =   1095
   End
   Begin VB.Label Label36 
      BackStyle       =   0  'Transparent
      Caption         =   "Net Amount"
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
      TabIndex        =   39
      Top             =   5880
      Width           =   1695
   End
   Begin VB.Line Line10 
      X1              =   0
      X2              =   12924.51
      Y1              =   7920
      Y2              =   7920
   End
   Begin VB.Label Label15 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Bill Amount"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8640
      TabIndex        =   30
      Top             =   7440
      Width           =   2175
   End
   Begin VB.Line Line5 
      X1              =   5797.912
      X2              =   12924.51
      Y1              =   7350
      Y2              =   7350
   End
   Begin VB.Line Line4 
      X1              =   5797.912
      X2              =   5797.912
      Y1              =   5640
      Y2              =   7920
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Addnl. Tax (2)"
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
      Left            =   9840
      TabIndex        =   22
      Top             =   6960
      Width           =   1695
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Surcharge"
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
      Left            =   9840
      TabIndex        =   20
      Top             =   6240
      Width           =   1215
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Cess"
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
      Left            =   9840
      TabIndex        =   19
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Label lbladdtax 
      BackStyle       =   0  'Transparent
      Caption         =   "Addnl. Tax "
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
      Left            =   6480
      TabIndex        =   18
      Top             =   6960
      Width           =   1215
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Tax Amt."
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
      Left            =   6480
      TabIndex        =   17
      Top             =   6600
      Width           =   1095
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Taxable Amt."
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
      Left            =   6480
      TabIndex        =   16
      Top             =   6240
      Width           =   1815
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Tax Code"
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
      Left            =   6480
      TabIndex        =   15
      Top             =   5760
      Width           =   1215
   End
   Begin VB.Line Line3 
      X1              =   0
      X2              =   13045.3
      Y1              =   5640
      Y2              =   5640
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   13045.3
      Y1              =   1680
      Y2              =   1680
   End
   Begin VB.Line Line1 
      X1              =   3986.064
      X2              =   3986.064
      Y1              =   0
      Y2              =   1680
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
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
      Left            =   7320
      TabIndex        =   6
      Top             =   1200
      Width           =   735
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Chln No."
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
      Left            =   4200
      TabIndex        =   5
      Top             =   1200
      Width           =   1935
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Per"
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
      Left            =   4200
      TabIndex        =   4
      Top             =   720
      Width           =   1935
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Supplier"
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
      Left            =   4200
      TabIndex        =   3
      Top             =   240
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
      Left            =   360
      TabIndex        =   2
      Top             =   1200
      Width           =   2295
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Last Doc.No."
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
      TabIndex        =   1
      Top             =   720
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Document Date"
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
      Top             =   240
      Width           =   1935
   End
End
Attribute VB_Name = "frmpurchase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
    Public entrymode As String
    Public mmaintype As String
    Public msubtype As String
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    
    Dim msqlstr As String
    Dim rspurch As New ADODB.Recordset
    Dim rsstock As New ADODB.Recordset
    Dim rsitemcode As New ADODB.Recordset
    Dim rsitemname As New ADODB.Recordset
    Dim rsallocation As New ADODB.Recordset
    Dim rsaddon As New ADODB.Recordset
    Dim rstax As New ADODB.Recordset
    Dim entrymodep As String
    Dim conn As New ADODB.Connection
    Dim mrow As Integer
    Dim mrowsel As Integer
    Dim mcolsel As Integer
    Dim msno As String
    Dim i As Integer
    Dim x As Integer
    Dim mx As Integer
    Dim mgodown As String
    Dim mdefgodown As String
    Dim mtempstock As String
    Dim mpartycode As String
    Dim mpickfrom As String
    Dim mitemcarr As Boolean
    Dim msalesman As String
Private Sub addon_addonaccept()
        addon.Visible = False
        Call lockcontroltagwise(frmpurchase, True, "")
End Sub
Private Sub addon_addondiscard()
        addon.Visible = False
        Call lockcontroltagwise(frmpurchase, True, "")
End Sub

Private Sub cmballocation_Click()
        rsallocation.CursorLocation = adUseClient
        rsallocation.Open "select * from allocations where name='" + gridallocation.TextMatrix(mrow, 0) + "' and Dft='" + cmballocation.text + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rsallocation.EOF = False Then
           If rsallocation.Fields("RelatedTo") <> "" Then
              Dim mrelatedto  As String
              Dim mrelatedto1 As String
              mrelatedto = rsallocation.Fields("RelatedTo")
              If InStr(1, mrelatedto, "~") <> 0 Then
                 Do While mrelatedto <> ""
                    mrelatedto1 = Mid(mrelatedto, 1, InStr(1, mrelatedto, "~") - 1)
                    For i = 0 To gridallocation.Rows - 1
                        If gridallocation.TextMatrix(i, 0) = Mid(mrelatedto1, 1, InStr(1, mrelatedto1, "^") - 1) Then
                           gridallocation.TextMatrix(i, 1) = Mid(mrelatedto1, InStr(1, mrelatedto1, "^") + 1, Len(mrelatedto1))
                        End If
                    Next
                    mrelatedto = Mid(mrelatedto, InStr(1, mrelatedto, "~") + 1, Len(mrelatedto))
                 Loop
              End If
           End If
        End If
        rsallocation.Close
End Sub
Private Sub cmballocation_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           gridallocation.TextMatrix(mrow, 1) = cmballocation.text
           cmballocation.Visible = False
           If mrow = gridallocation.Rows - 1 Then
              cmbgodown.SetFocus
              Exit Sub
           End If
           If mrow < gridallocation.Rows - 1 Then
              mrow = mrow + 1
              gridallocation.RowSel = mrow
              gridallocation.ColSel = 1
              gridallocation.Row = mrow
              gridallocation_Click
           End If
        End If
End Sub
Private Sub cmbexciseper_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then txtchlnnumber.SetFocus
End Sub
Private Sub cmbgodown_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then txtqty.SetFocus
End Sub
Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           rsitemcode.MoveFirst
           rsitemcode.Find ("code='" & cmbitemcode.text & "'")
           If rsitemcode.EOF = False Then
              cmbitemname.text = rsitemcode.Fields("name")
              lblunit.Caption = rsitemcode.Fields("unit")
              Call unitconversionfind(cmbitemcode.text, lblunit.Caption, lblunit1, txtfactor, lbloperator, txtqty1)
              allocationsetingrid
              If gridallocation.Rows <> 0 And gridallocation.Cols <> 0 Then
                 gridallocation.Row = 0
                 gridallocation.RowSel = 0
                 gridallocation_Click
              Else
                 cmbgodown.SetFocus
              End If
           End If
        End If
End Sub
Private Sub cmbmachine_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then cmdprodadd.SetFocus
End Sub
Private Sub cmbparty_Click()
        Dim rsmaster As New ADODB.Recordset
        rsmaster.CursorLocation = adUseClient
        rsmaster.Open "select * from address where name='" + cmbparty.text + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsmaster.EOF = False Then
           mpartycode = rsmaster.Fields("code")
           msalesman = rsmaster.Fields("salesman")
           txtcrperiod.text = rsmaster.Fields("crperiod")
        End If
        rsmaster.Close
End Sub
Private Sub cmbparty_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then cmbexciseper.SetFocus
End Sub

Private Sub cmbtaxname_click()
        rstax.CursorLocation = adUseClient
        rstax.Open "select * from taxmaster where name='" + cmbtaxname.text + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rstax.EOF = False Then
           cmbtaxcode.text = rstax.Fields("code")
           txttax.text = Round(Val(txttaxable.text) * rstax.Fields("pct") / 100, 2)
           txtsurcharge.text = Round(Val(txttaxable.text) * rstax.Fields("surcharge") / 100, 2)
           txtaddtax.text = Round(Val(txttaxable.text) * rstax.Fields("addtax") / 100, 2)
        Else
           txttaxable.text = "0"
           txttax.text = "0"
           txtsurcharge.text = "0"
           txtaddtax.text = "0"
        End If
        rstax.Close
        billamtcalc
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
        If Val(txtqty.text) = 0 Or Val(txtactqty.text) = 0 Then
           MsgBox "Dear " + guser + ", Qty. or Actual recvd. qty not accept zero.", vbOKOnly + vbInformation
           Exit Sub
        End If
        
        If lblunit.Caption = "" Then
           MsgBox "Dear " + guser + ", Please check product unit not select proper", vbOKOnly + vbInformation
           Exit Sub
        End If
        
        mgodown = findvalue("select code from stores where name='" + cmbgodown.text + "'")
        rsstock.CursorLocation = adUseServer
        If entrymodep = "Add" Then
           rsstock.Open "select * from " + mtempstock + " where 1=2", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
           rsstock.AddNew
        Else
           rsstock.Open "select * from " + mtempstock + " where type='" + mtype + "' and srl='" + msrl + "' and sno='" + txtsno.text + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
           If rsstock.EOF = True Then
              rsstock.Close
              rsstock.CursorLocation = adUseServer
              rsstock.Open "select * from " + mtempstock, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
              rsstock.AddNew
           End If
        End If
        With rsstock
             .Fields("yearcode") = gyearcode
             .Fields("maintype") = "PR"
             .Fields("subtype") = "IC"
             .Fields("type") = mtype
             .Fields("prefix") = mprefix
             .Fields("srl") = msrl
             .Fields("branch") = gbranch
             .Fields("sno") = txtsno.text
             .Fields("code") = cmbitemcode.text
             
             rsitemcode.MoveFirst
             rsitemcode.Find ("code='" + cmbitemcode.text + "'")
             If rsitemcode.EOF = False Then
                .Fields("QCRequire") = rsitemcode.Fields("QAReqd")
             End If
             
             .Fields("currname") = "INR"
             .Fields("currrate") = 1
             .Fields("docdate") = datedoc.mdocdate
             .Fields("qty") = Val(txtactqty.text)
             .Fields("qty2") = Val(txtactqty1.text)
             .Fields("unit") = lblunit.Caption
             .Fields("perunit") = IIf(chkactrateon.Value = 1, lblunit1.Caption, lblunit.Caption)
             .Fields("rate") = Val(txtrate.text)
             .Fields("disc") = Val(txtdisc.text)
             .Fields("discamt") = Val(txtdiscamt.text)
             .Fields("amt") = Val(txtprodamt.text)
             .Fields("unitrate") = Val(txtrate.text)
             
             .Fields("store") = IIf(mgodown <> "", mgodown, "000001")
             .Fields("ordnumber") = IIf(txtordnumber.text <> "", txtordnumber.text, "")
             .Fields("narr") = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
             .Fields("notinstock") = 0
             .Fields("branch") = gbranch
             .Fields("zqty") = Trim(Str(Val(txtqty.text)))
             .Fields("chlnnumber") = ""
             .Fields("rateper") = Val(txtrateper.text)
             .Fields("batch") = IIf(txtbatch.text <> "", txtbatch.text, "")
             .Fields("mfgdate") = datedoc.mdocdate
             .Fields("mrp") = Val(txtmrp.text)
             .Fields("expdate") = datedoc.mdocdate
             .Fields("chlndate") = datedoc.mdocdate
             .Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
             .Fields("taxable") = Val(txtprodamt.text)
             .Fields("acceptedqty") = Val(txtactqty.text)
             .Fields("pending") = Val(txtqty.text)
             .Fields("qty2") = Val(txtqty1.text)
             .Fields("unit2") = IIf(lblunit1.Visible = True, lblunit1.Caption, "")
             .Fields("invoiceqty") = Val(txtqty.text)
             .Fields("authorise") = "A01"
             .Fields("authids") = guser
             .Fields("prodate") = datedoc.mdocdate
             .Fields("HWSerial") = ghwserial
             .Fields("HWSerial2") = ghwserial2
             .Fields("cancelled") = 0
             .Fields("firstsno") = IIf(mrowsel = 1, 1, 0)
             For i = 1 To gridallocation.Rows - 1
                 .Fields("X" + gridallocation.TextMatrix(i, 0)) = IIf(gridallocation.TextMatrix(i, 1) <> "", gridallocation.TextMatrix(i, 1), "")
             Next
             .Update
             'Newrate,newratentry,salesman,yearcode,srl,prefix,orddate,taxable,crperiod,touchvalue
             'authorise,authids,billnumber,billdate,
        End With
        rsstock.Close
        sptotamtcalc
        billamtcalc
        
        If Val(txtrecord.text) = 0 Then
           Call prodaddon.tempsavedata("PR", "IC", mtype, mprefix, msrl, txtsno.text, cmbitemcode.text)
        
           lblqty.Caption = findvalue("select isnull(sum(qty),0) as qty from " + mtempstock, "qty")
            
           msqlstr = " from " + mtempstock + " as a"
           msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=a.code"
           msqlstr = msqlstr + " inner join stores on stores.code=a.store"
           msqlstr = msqlstr + " order by a.sno"
           Call griddataentrysetting("DATEENTRY - INWARD CHALLAN", msqlstr, gridprod)
            
           If mitemcarr = True Then
              mitemcarr = False
              pendingordcalc
              txtsno.text = findsno(gridprod.TextMatrix(gridprod.Rows - 1, 1))
              If Val(txtpendingqty.text) > Val(txtordqty.text) Then
                 MsgBox "Dear " + guser + ", Total Entered quantity greater then order qty.", vbOKOnly + vbInformation
                 Exit Sub
              End If
           Else
              Call lockcontroltagwise(frmpurchase, True, "")
              frameproduct.Visible = False
              mitemcarr = False
              If entrymodep = "Add" Then cmdprodadd.SetFocus
           End If
        Else
           mitemcarr = False
           If entrymodep = "Edit" Then Call repeatrecord(txtsno.text)
           Call lockcontroltagwise(frmpurchase, True, "")
           frameproduct.Visible = False
        End If
End Sub
Private Sub cmdaddon_Click()
        addon.Top = (frmpurchase.Height - addon.Height) / 2
        addon.Left = (frmpurchase.Width - addon.Width) / 2
        addon.Visible = True
End Sub
Private Sub cmdcarry_Click()
        mitemcarr = True
        cmdaccept_Click
End Sub
Private Sub cmddiscard_Click()
        frameproduct.Visible = False
        Call lockcontroltagwise(frmpurchase, True, "")
        cmdprodadd.SetFocus
End Sub
Private Sub cmdexcise_Click()
        excise.Top = (frmpurchase.Height - excise.Height) / 2
        excise.Left = (frmpurchase.Width - excise.Width) / 2
        excise.Visible = True
End Sub
Private Sub cmdexit_Click()
        rsitemcode.Close
        rsitemname.Close
        rsstock.CursorLocation = adUseServer
        rsstock.Open "drop table " + mtempstock, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
        addon.deletetempfile
        Unload frmpurchase
End Sub
Private Sub cmdpickorder_Click()
        If cmbparty.text = "" Then
           cmbparty.SetFocus
           MsgBox "Dear User, Please select party name first", vbOKOnly + vbInformation
           Exit Sub
        End If
        mpartycode = findvalue("select code from master where flag='L' and name='" + cmbparty.text + "'", "name")
        If mpartycode <> "" Then
           mpickfrom = "ordersstk"
           frmpickdata.mrepstr = " from ordersstk as a"
           frmpickdata.mrepstr = frmpickdata.mrepstr + " inner join master on master.code=a.party"
           frmpickdata.mrepstr = frmpickdata.mrepstr + " inner join itemmaster on itemmaster.code=a.code"
           frmpickdata.mrepstr = frmpickdata.mrepstr + " where a.party='" + mpartycode + "' and a.pending>0"
           frmpickdata.mrepstr = frmpickdata.mrepstr + " order by a.docdate,a.srl,a.sno"
           frmpickdata.mrepcode = "PICKDATA - PURCHASE ORDER"
           frmpickdata.mformopen = "frmpurchase"
           frmpickdata.lblheading.Caption = "Pick From Order"
           frmpickdata.Show
        End If
End Sub
Private Sub cmdprodadd_Click()
        Call lockcontroltagwise(frmpurchase, False, "")
        entrymodep = "Add"
        frameproduct.Top = (frmpurchase.Height - frameproduct.Height) / 2
        frameproduct.Left = (frmpurchase.Width - frameproduct.Width) / 2
        frameproduct.Visible = True
        Call txtboxtextblanktagwise(frmpurchase, "PROD")
        msno = gridprod.TextMatrix(gridprod.Rows - 1, 1)
        txtsno.text = findsno(msno)
        txtrateper.text = "1"
        txtrecord.text = ""
        cmbitemcode.SetFocus
End Sub
Private Sub cmdprodaddon_Click()
        Call lockcontroltagwise(frmpurchase, False, "PROD")
        prodaddon.Top = (frmpurchase.Height - prodaddon.Height) / 2
        prodaddon.Left = (frmpurchase.Width - prodaddon.Width) / 2
        prodaddon.Visible = True
        prodaddon.msno = txtsno.text
        'prodaddon.getfirstrow
End Sub
Private Sub cmdprodchange_Click()
        mrowsel = gridprod.RowSel
        rsstock.CursorLocation = adUseClient
        rsstock.Open "select * from " + mtempstock + " where type+sno='" + mtype + gridprod.TextMatrix(mrowsel, 1) + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsstock.EOF = False Then
           entrymodep = "Edit"
           With rsstock
                txtsno.text = .Fields("sno")
                cmbitemcode.text = .Fields("code")
                txtactqty.text = .Fields("qty")
                txtactqty1.text = .Fields("qty2")
                lblunit.Caption = .Fields("unit")
                chkrateon.Value = IIf(.Fields("perunit") = lblunit.Caption, 1, 0)
                                
                txtrate.text = .Fields("rate")
                txtdisc.text = .Fields("disc")
                txtdiscamt.text = .Fields("discamt")
                txtprodamt.text = .Fields("amt")
                mgodown = findvalue("select name from stores where code='" + .Fields("store") + "'", "name")
                If mgodown <> "" Then cmbgodown.text = mgodown
                txtordnumber.text = .Fields("ordnumber")
                txtprodnarr.text = .Fields("narr")
                txtrateper.text = .Fields("rateper")
                txtbatch.text = .Fields("batch")
                Call datemfg.getdate(.Fields("mfgdate"))
                txtmrp.text = .Fields("mrp")
                txtactqty.text = .Fields("acceptedqty")
                txtqty.text = .Fields("pending")
                txtqty1.text = .Fields("qty2")
                lblunit1.Caption = .Fields("unit2")
                txtqty.text = .Fields("invoiceqty")
                
                rsitemcode.MoveFirst
                rsitemcode.Find ("code='" & cmbitemcode.text & "'")
                If rsitemcode.EOF = False Then
                   cmbitemname.text = rsitemcode.Fields("name")
                   Call unitconversionfind(cmbitemcode.text, lblunit.Caption, lblunit1, txtfactor, lbloperator, txtqty1)
                   allocationsetingrid
                End If
                
                For i = 0 To gridallocation.Rows - 1
                    gridallocation.TextMatrix(i, 1) = .Fields("X" + gridallocation.TextMatrix(i, 0))
                Next
                pendingordcalc
           End With
        End If
        rsstock.Close

        frameproduct.Top = (frmpurchase.Height - frameproduct.Height) / 2
        frameproduct.Left = (frmpurchase.Width - frameproduct.Width) / 2
        frameproduct.Visible = True
End Sub
Private Sub cmdrepeation_Click()
        If framerepeat.Visible = True Then
           framerepeat.Visible = False
        Else
           framerepeat.Visible = True
        End If
End Sub
Private Sub cmdsave_Click()
        If gridprod.Rows = 1 Then
           MsgBox "Dear " + guser + ", No product detail entered", vbOKOnly + vbInformation
           Exit Sub
        End If
        If cmbparty.text = "" Then
           cmbparty.SetFocus
           Exit Sub
        End If
        If txtchlnnumber.text = "" Then
           txtchlnnumber.SetFocus
           Exit Sub
        End If
        If cmbtaxcode.text = "" Or cmbtaxname.text = "" Then
           MsgBox "Dear " + guser + ", Tax Code or Name not accept blank", vbOKOnly + vbInformation
           Exit Sub
        End If
        If entrymode = "Add" Then
           docno.mtype = mtype
           docno.getdefaultvar
           Call docno.getdocno(datedoc.mdocdate, mtype, "lastserial")
           If docno.mvauto = "N" Then
              docno.Top = (frmpurchase.Height - docno.Height) / 2
              docno.Left = (frmpurchase.Width - docno.Width) / 2
              docno.Visible = True
           End If
           
           'myearcode = findyearcode(datedoc.mdocdate)
           'mprefix = getprefix("M", datedoc.mdocdate)
           'txtsrl.Text = finddocno("select isnull(max(srl),'') as srl from purchase where yearcode='" + myearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
           'Debug.Print "select isnull(max(srl),'') as srl from purchase where yearcode='" + myearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "'"
           'msrl = txtsrl.Text
        End If
        savedata
End Sub
Private Sub datedoc_nextsetfocus()
        cmbparty.SetFocus
End Sub
Private Sub docno_cmdaccept()
        docno.Visible = False
        savedata
End Sub
Private Sub docno_cmddiscard()
        docno.Visible = False
End Sub
Private Sub excise_exciseaccept()
        excise.Visible = False
        billamtcalc
End Sub
Private Sub excise_excisediscard()
        excise.Visible = False
End Sub
Private Sub Form_Activate()
        datedoc.datesetfocus
End Sub
Private Sub Form_Load()
        'DATEENTRY - INWARD CHALLAN
        frmpurchase.Height = 9390
        frmpurchase.Width = 13018
        Call formsetting(frmpurchase)
        Call datedoc.getdate(Date)
        Call datemfg.getdate(Date)
        datedoc.periodcheck = ""
        Call comboboxaddfromdata(cmbitemcode, "select code from itemmaster order by code", "code")
        Call comboboxaddfromdata(cmbitemname, "select name from itemmaster order by name", "name")
        Call comboboxaddfromdata(cmbtaxcode, "select code from taxmaster where scope='P' order by code", "code")
        Call comboboxaddfromdata(cmbtaxname, "select name from taxmaster where scope='P' order by name", "name")
        Call comboboxaddfromdata(cmbgodown, "select name from stores where branch='" + gbranch + "' order by name", "name")
        Call comboboxaddfromdata(cmbparty, "select name from master where flag='L' and basegr in ('S','U')", "name")
        
        Call txtboxtextblank(frmpurchase)
        
        rsitemcode.CursorLocation = adUseClient
        rsitemcode.Open "select * from itemmaster order by code", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        rsitemname.CursorLocation = adUseClient
        rsitemname.Open "select * from itemmaster order by name", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        
        mtempstock = tempfilecreate("stock", "")
        Call griddataentryheadingset("DATEENTRY - INWARD CHALLAN", gridprod)
        Call datedoc.getdate(Date)
        Call datemfg.getdate(Date)
        Call datechallan.getdate(Date)
                
        Call addon.variabledefine(gyearcode, "IC", mtype, mprefix, msrl)
        Call prodaddon.variabledefine(gyearcode, "@D", mtype, mprefix, msrl)
        Call excise.variabledefine(gyearcode, "IC", mtype, mprefix, msrl)
        excise.getdataexcise
        Call addon.getdata("IC", mtype)
        Call prodaddon.getdata("IC", mtype)
        doctypedefaultvar
        mpickfrom = "ordersstk"

        If entrymode = "Edit" Then getdataedit
End Sub
Private Function allocationsetingrid()
        rsallocation.CursorLocation = adUseClient
        rsallocation.Open "select allocation from allocated  where code='" + cmbitemcode.text + "' and allocation<>'Quality'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rsallocation.EOF = False Then
           rsallocation.MoveFirst
           gridallocation.Rows = 0
           gridallocation.Cols = 2
           Do Until rsallocation.EOF
              gridallocation.Rows = gridallocation.Rows + 1
              mrow = gridallocation.Rows - 1
              gridallocation.TextMatrix(mrow, 0) = rsallocation.Fields("allocation")
              rsallocation.MoveNext
           Loop
           gridallocation.ColWidth(0) = 800
           gridallocation.ColWidth(1) = 1500
           gridallocation.FixedCols = 1
        Else
           gridallocation.Rows = 0
           gridallocation.Cols = 0
        End If
        rsallocation.Close
End Function
Private Sub gridallocation_Click()
        If gridallocation.ColSel = 0 Then Exit Sub
        mrow = gridallocation.RowSel
        Call comboboxaddfromdata(cmballocation, "select dft from allocations where name='" + gridallocation.TextMatrix(mrow, 0) + "'", "dft")
        With gridallocation
             .Row = mrow
             .Col = 1
             cmballocation.Top = .Top + .CellTop
             cmballocation.Left = .Left + .CellLeft
             cmballocation.Width = .CellWidth - 250
             cmballocation.text = .TextMatrix(mrow, 1)
             cmballocation.Visible = True
        End With
        cmballocation.SetFocus
End Sub
Private Function gridheadingsetting()
        With gridprod
             .Rows = 2
             .Cols = 26
             mrow = 0
             .TextMatrix(mrow, 1) = "Sno."
             .TextMatrix(mrow, 2) = "Product Code"
             .TextMatrix(mrow, 3) = "Product Name"
             .TextMatrix(mrow, 4) = "Store"
             .TextMatrix(mrow, 5) = "Qty."
             .TextMatrix(mrow, 6) = "Rate"
             .TextMatrix(mrow, 7) = "Per"
             .TextMatrix(mrow, 8) = "Value"
             
             .FixedRows = 1
             .ColWidth(0) = 0
             .ColWidth(1) = 500
             .ColWidth(2) = 1500
             .ColWidth(3) = 3000
             .ColWidth(4) = 2000
             .ColWidth(5) = 1000
             .ColWidth(6) = 1200
             .ColWidth(7) = 0
             .ColWidth(8) = 0
        End With
End Function
Private Sub txtlastsrl_Change()
        txtlastsrl.text = ""
End Sub
Private Sub txtnarr_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then cmdaddon.SetFocus
End Sub
Private Function getdataedit()
        rspurch.CursorLocation = adUseClient
        rspurch.Open "select * from purchase where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rspurch.EOF = False Then
           rsstock.CursorLocation = adUseServer
           rsstock.Open "insert into " + mtempstock + " select * from stock where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
           Call datedoc.getdate(rspurch.Fields("docdate"))
           txtchlnnumber.text = rspurch.Fields("billnumber")
           Call datechallan.getdate(rspurch.Fields("billdate"))
           txtamt1.text = rspurch.Fields("amt1")
           txtamt.text = rspurch.Fields("amt")
           cmbparty.text = findvalue("select name from master where code='" + rspurch.Fields("code") + "' and flag='L'", "name")
           cmbtaxname.text = findvalue("select name from taxmaster where scope='P' and code='" + rspurch.Fields("taxcode") + "'", "name")
           mpartycode = rspurch.Fields("code")
           txtsrl.text = rspurch.Fields("srl")
           billamtcalc
           msqlstr = " from " + mtempstock + " as a"
           msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=a.code"
           msqlstr = msqlstr + " inner join stores on stores.code=a.store"
           msqlstr = msqlstr + " order by a.sno"
           Call griddataentrysetting("DATEENTRY - INWARD CHALLAN", msqlstr, gridprod)
        End If
        rspurch.Close
        gridprod.Rows = gridprod.Rows + 1
        gridprod.FixedRows = 1
End Function
Private Sub prodaddon_addonaccept()
        prodaddon.Visible = False
        Call lockcontroltagwise(frmpurchase, True, "PROD")
End Sub
Private Sub prodaddon_addondiscard()
        prodaddon.Visible = False
        Call lockcontroltagwise(frmpurchase, True, "PROD")
End Sub
Private Sub txtactqty_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           If txtactqty1.Visible = True Then
              txtactqty1.SetFocus
           Else
              txtrate.SetFocus
           End If
        End If
End Sub
Private Sub txtamt1_KeyPress(KeyAscii As Integer)
        Call numtxt(KeyAscii, txtamt1)
End Sub
Private Sub txtamt1_LostFocus()
        billamtcalc
End Sub
Private Sub txtchlnnumber_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then datechallan.datesetfocus
End Sub
Private Sub txtcrperiod_KeyPress(KeyAscii As Integer)
        Call numtxt(KeyAscii, txtcrperiod)
End Sub
Private Sub txtdisc_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then txtdiscamt.SetFocus
        Call numtxt(KeyAscii, txtdisc)
End Sub
Private Sub txtdisc_LostFocus()
        prodamtcalc
End Sub
Private Sub txtdiscamt_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then txtprodnarr.SetFocus
        Call numtxt(KeyAscii, txtdiscamt)
End Sub
Private Sub txtdiscamt_LostFocus()
        prodamtcalc
End Sub
Private Sub txtmrp_KeyPress(KeyAscii As Integer)
        Call numtxt(KeyAscii, txtmrp)
End Sub
Private Sub txtprodnarr_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then cmdaccept.SetFocus
End Sub
Private Sub txtqty_GotFocus()
        txtqty.SelLength = Len(txtqty.text)
End Sub
Private Sub txtqty_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           If txtqty1.Visible = True Then
              txtqty1.SetFocus
           Else
              txtactqty.SetFocus
           End If
        End If
        Call numtxt(KeyAscii, txtqty)
End Sub
Private Sub txtqty_LostFocus()
        Call unitconversion(txtfactor, lbloperator, txtqty, txtqty1, 0, lblunit.Caption, lblunit1.Caption)
        txtactqty.text = Val(txtqty.text)
        txtactqty1.text = Val(txtactqty1.text)
        prodamtcalc
End Sub
Private Sub txtqty1_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then txtactqty.SetFocus
        Call numtxt(KeyAscii, txtqty1)
End Sub
Private Sub txtqty1_LostFocus()
        If Val(txtqty1.text) <> 0 Then Call unitconversion(txtfactor, lbloperator, txtqty, txtqty1, 1, lblunit.Caption, lblunit1.Caption)
        txtactqty.text = Val(txtqty.text)
        txtactqty1.text = Val(txtactqty1.text)
        prodamtcalc
End Sub
Private Sub txtrate_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then txtrateper.SetFocus
        Call numtxt(KeyAscii, txtrate)
End Sub
Private Function prodamtcalc()
        If chkrateon.Visible = True Then
           If chkrateon.Value = 1 Then
              txtamt.text = Round(Val(txtqty1.text) * Val(txtrate.text), 2)
           Else
              txtamt.text = Round((Val(txtqty.text) / Val(txtrateper.text)) * Val(txtrate.text), 2)
           End If
        Else
           txtamt.text = Round((Val(txtqty.text) / Val(txtrateper.text)) * Val(txtrate.text), 2)
        End If
        txtdiscnet.text = Val(txtdiscamt.text) + (IIf(Val(txtdisc.text) <> 0, Round(Val(txtdisc.text) * Val(txtamt.text) / 100, 2), 0))
        txtprodamt.text = Val(txtamt.text) - Val(txtdiscnet.text)
End Function
Private Function sptotamtcalc()
        txtamt1.text = findvalue("select isnull(sum(amt),0) as amt from " + mtempstock, "amt")
        billamtcalc
End Function
Private Sub txtrate_LostFocus()
        prodamtcalc
End Sub
Private Sub txtrateper_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then txtdisc.SetFocus
        Call numtxt(KeyAscii, txtrateper)
End Sub
Private Sub txtrateper_LostFocus()
        prodamtcalc
End Sub
Public Function pickdata()
       Dim mlinkdocno As String
       mlinkdocno = frmpickdata.mlinkdocno
       If mlinkdocno = "" Then Exit Function
       Dim rspick As New ADODB.Recordset
       rspick.CursorLocation = adUseClient
       If mpickfrom = "ordersstk" Then
          rspick.Open "select * from ordersstk where (yearcode+type+prefix+srl+sno in(" + mlinkdocno + "))", frmmain.cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
       End If
       If rspick.EOF = False Then
          rspick.MoveFirst
          msno = gridprod.TextMatrix(gridprod.Rows - 1, 1)
          msno = findsno(msno)
          rsstock.CursorLocation = adUseServer
          rsstock.Open "select * from " + mtempstock + " where 1=2", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
          Do Until rspick.EOF
             With rsstock
                  .AddNew
                  .Fields("ordnumber") = rspick.Fields("yearcode") + rspick.Fields("type") + rspick.Fields("prefix") + rspick.Fields("sno") + rspick.Fields("srl")
                  .Fields("yearcode") = gyearcode
                  .Fields("maintype") = "PR"
                  .Fields("subtype") = "IC"
                  .Fields("type") = mtype
                  .Fields("prefix") = mprefix
                  .Fields("srl") = msrl
                  .Fields("branch") = gbranch
                  .Fields("sno") = msno
                  .Fields("code") = rspick.Fields("code")
                  .Fields("currname") = "INR"
                  .Fields("currrate") = 1
                  .Fields("docdate") = datedoc.mdocdate
                  .Fields("qty") = rspick.Fields("pending")
                  .Fields("qty2") = 0
                  .Fields("unit") = rspick.Fields("unit")
                  .Fields("perunit") = rspick.Fields("perunit")
                  .Fields("rate") = rspick.Fields("rate")
                  .Fields("disc") = rspick.Fields("disc")
                  .Fields("discamt") = rspick.Fields("discamt")
                  .Fields("amt") = rspick.Fields("pending") * rspick.Fields("rate")
                  rsitemcode.MoveFirst
                  rsitemcode.Find ("code='" + rspick.Fields("code") + "'")
                  If rsitemcode.EOF = False Then
                     .Fields("QCRequire") = rsitemcode.Fields("QaReqd")
                     If rsitemcode.Fields("batchreq") = True Then
                     Else
                        txtbatch.text = ""
                     End If
                     .Fields("batch") = txtbatch.text
                     .Fields("mfgdate") = datedoc.mdocdate
                     .Fields("mrp") = 0
                  End If
                  .Fields("store") = rspick.Fields("store")
                  .Fields("narr") = rspick.Fields("narr")
                  .Fields("notinstock") = 0
                  .Fields("branch") = gbranch
                  .Fields("zqty") = Trim(Str(Val(rspick.Fields("pending"))))
                  .Fields("chlnnumber") = ""
                  .Fields("rateper") = rspick.Fields("rateper")
                  .Fields("expdate") = datedoc.mdocdate
                  .Fields("chlndate") = datedoc.mdocdate
                  .Fields("orddate") = rspick.Fields("docdate")
                  .Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
                  .Fields("taxable") = rspick.Fields("pending") * rspick.Fields("rate")
                  .Fields("acceptedqty") = rspick.Fields("pending")
                  .Fields("pending") = rspick.Fields("pending")
                  .Fields("qty2") = rspick.Fields("pending")
                  .Fields("unit2") = rspick.Fields("unit2")
                  .Fields("invoiceqty") = rspick.Fields("pending")
                  .Fields("authorise") = "A01"
                  .Fields("authids") = guser
                  .Fields("prodate") = datedoc.mdocdate
                  .Fields("HWSerial") = ghwserial
                  .Fields("HWSerial2") = ghwserial2
                  .Fields("cancelled") = 0
                  .Fields("firstsno") = IIf(Val(msno) = 1, 1, 0)
                  rsallocation.CursorLocation = adUseClient
                  rsallocation.Open "select name from allocations group by name", frmmain.cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
                  If rsallocation.EOF = False Then
                     rsallocation.MoveFirst
                     Do Until rsallocation.EOF
                        For i = 1 To gridallocation.Rows - 1
                            .Fields("X" + rsallocation.Fields("name")) = rspick.Fields("X" + rsallocation.Fields("name"))
                        Next
                        rsallocation.MoveNext
                     Loop
                  End If
                  rsallocation.Close
                  .Update
                  Call prodaddon.blankrecordadd("@D", "PR", "IC", mtype, mprefix, msrl, msno, rspick.Fields("code"))
                  msno = findsno(msno)
             End With
             rspick.MoveNext
          Loop
          rsstock.Close
       End If
       rspick.Close
       sptotamtcalc
       billamtcalc
        
        
       msqlstr = " from " + mtempstock + " as a"
       msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=a.code"
       msqlstr = msqlstr + " inner join stores on stores.code=a.store"
       msqlstr = msqlstr + " order by a.sno"
       Call griddataentrysetting("DATEENTRY - INWARD CHALLAN", msqlstr, gridprod)
End Function
Private Function pendingordcalc()
        If txtordnumber.text = "" Then Exit Function
        txtordqty.text = findvalue("select sum(pending) as qty from ordersstk where yearcode+type+prefix+sno+srl='" + txtordnumber.text + "'", "qty")
        txtpendingqty.text = Val(txtordqty.text) - Val(findvalue("select sum(qty) as qty from " + mtempstock + " where ordnumber='" + txtordnumber.text + "'", "qty"))
End Function
Private Function billamtcalc()
        Call excise.getassesableamt(Val(txtamt1.text))
        txtexciseamt.text = excise.mexciseamt
        txttaxable.text = Val(txtamt1.text) + Val(txtexciseamt.text)
        txtbillamt.text = Val(txtamt1.text) + Val(txttax.text) + Val(txtsurcharge.text) + Val(txtaddtax.text) + Val(txtexciseamt.text)
End Function
Private Function batchcount()
        txtbatch.text = findvalue("select isnull(max(batch),'') as batch from " + mtempstock, "batch")
        If Trim(txtbatch.text) = "" Then txtbatch.text = findvalue("select isnull(max(batch),'') as batch from stock", "batch")
        If Trim(txtbatch.text) <> "" Then txtbatch.text = Val(txtbatch.text) + 1
End Function
Private Function savedata()
        Dim mtouchvalue As String
        Dim mtouchdate As String
        Dim mtime As String
        If entrymode = "Add" Then
           mprefix = docno.mprefix
           msrl = docno.msrl
        End If
        
        rsstock.CursorLocation = adUseServer
        rsstock.Open "select getdate() as touchdate", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        mtouchdate = Format(rsstock.Fields("touchdate"), "dd/mm/yyyy")
        mtouchvalue = Format(rsstock.Fields("touchdate"), "hh:mm:ss")
        mtouchvalue = Mid(mtouchdate, 7, 4) + Mid(mtouchdate, 4, 2) + Mid(mtouchdate, 1, 2) + Mid(mtouchvalue, 1, 2) + Mid(mtouchvalue, 4, 2)
        mtouchdate = rsstock.Fields("touchdate")
        rsstock.Close
        
        Dim mdate As String
        mdate = Format(datedoc.mdocdate, "mm/dd/yyyy")
        
        frmmain.cnndatabase.BeginTrans
        
        If entrymode = "Edit" Then
           rsstock.CursorLocation = adUseServer
           rsstock.Open "delete from purchase where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
           rsstock.CursorLocation = adUseServer
           rsstock.Open "delete from stock where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
           rsstock.CursorLocation = adUseServer
           rsstock.Open "delete from [addon@d] where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
           rsstock.CursorLocation = adUseServer
           rsstock.Open "delete from addonoc where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
           rsstock.CursorLocation = adUseServer
           rsstock.Open "delete from HPCRLabour where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
           rsstock.CursorLocation = adUseServer
           rsstock.Open "delete from stockexcise where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
        End If
        
        Dim mqty As Currency
        Dim mqty2 As Currency
        mqty = Val(lblqty.Caption)
        mpartycode = findvalue("select code from master where name='" + cmbparty.text + "'", "code")
        
        
        'Purchase Table
        msqlstr = "insert into purchase"
        msqlstr = msqlstr + " (           AddTax2,         CurrName,CurrRate,MainType,SubType,      Type,           Prefix,           Srl,                         Amt,                                Amt1,                    TaxCode,                              Val1,                              TaxAmt,                            Taxable,                                Cess,                                   SurCharge,                                RoundOff,                   Code ,            DocDate,"
        msqlstr = msqlstr + "       BillNumber,                       BillDate,                                              Qty,            Branch,                         AddTax,                          zQty,                           CrPeriod,               ChlnDate,                Narr,                               AltAddress,         TouchValue,   Authorise,  AuthIds,           YearCode,            DelyCode,      aSurcharge,     HWSerial,                         ExcAmt,                             Qty2,    Cancelled,                CessAmt,               HWSERIAL2,        EnteredBy    ) values"
        msqlstr = msqlstr + " (" + Trim(Str(Val(txtaddtax2.text))) + ",'INR',      1,     'PR',   'IC',  '" + mtype + "','" + mprefix + "','" + msrl + "'," + Trim(Str(Val(txtbillamt.text))) + "," + Trim(Str(Val(txtamt1.text))) + ",'" + cmbtaxcode.text + "'," + Trim(Str(Val(txtamt1.text))) + "," + Trim(Str(Val(txttax.text))) + "," + Trim(Str(Val(txttaxable.text))) + "," + Trim(Str(Val(txtcess.text))) + "," + Trim(Str(Val(txtsurcharge.text))) + "," + Trim(Str(Val(txtroundoff.text))) + ",'" + mpartycode + "','" + mdate + "',"
        msqlstr = msqlstr + "'" + txtchlnnumber.text + "','" + Format(datechallan.mdocdate, "mm/dd/yyyy") + "'," + Trim(Str(mqty)) + ",'" + gbranch + "'," + Trim(Str(Val(txtaddtax.text))) + ",'" + Trim(Str(mqty)) + "'," + Trim(Str(Val(txtcrperiod.text))) + ",'" + mdate + "','" + IIf(txtnarr.text <> "", txtnarr.text, "") + "',0," + Trim(Str(mtouchvalue)) + ",'A00','" + guser + "','" + gyearcode + "' ,'" + mpartycode + "',     0,   '" + ghwserial + "'," + Trim(Str(Val(txtexciseamt.text))) + "," + Trim(Str(mqty2)) + ",  0," + Trim(Str(Val(txtcess.text))) + ",'" + ghwserial2 + "', '" + guser + "')"
        rsstock.CursorLocation = adUseServer
        rsstock.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
        
        'Stock
        msqlstr = "update " + mtempstock + " set yearcode='" + gyearcode + "',party='" + mpartycode + "',"
        msqlstr = msqlstr + "maintype='PR',subtype='IC',type='" + mtype + "',prefix='" + mprefix + "',srl='" + msrl + "',docdate='" + mdate + "',"
        msqlstr = msqlstr + "billnumber='" + txtchlnnumber.text + "',billdate='" + Format(datechallan.mdocdate, "mm/dd/yyyy") + "',"
        msqlstr = msqlstr + "salesman='" + msalesman + "',crperiod=" + Trim(Str(Val(txtcrperiod.text))) + ",touchvalue=" + Trim(Str(mtouchvalue)) + ",authids='" + guser + "',authorise='A00'"
        rsstock.CursorLocation = adUseServer
        rsstock.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
        rsstock.CursorLocation = adUseServer
        
        If entrymode = "Add" Then
           'Batch No. Update
           rsstock.CursorLocation = adUseClient
           rsstock.Open "select * from " + mtempstock + " order by sno", frmmain.cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
           If rsstock.EOF = False Then
              rsstock.MoveFirst
              Dim mbatch As String
              mbatch = findvalue("SELECT MAX(CAST(Batch AS Integer)) AS mval From stock WHERE (Branch = 'HO') AND (Qty > 0)", "batch")
              mbatch = Trim(Str(Val(mbatch) + 1))
              Do Until rsstock.EOF
                 rspurch.CursorLocation = adUseServer
                 rspurch.Open "update " + mtempstock + " set batch='" + mbatch + "' where sno='" + rsstock.Fields("sno") + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
                 mbatch = Trim(Str(Val(mbatch) + 1))
                 rsstock.MoveNext
              Loop
           End If
           rsstock.Close
        End If
        
        rsstock.CursorLocation = adUseServer
        rsstock.Open "update " + mtempstock + " set firstsno=1 where sno=(select min(sno) from " + mtempstock + " as a)", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
        
        rsstock.CursorLocation = adUseServer
        rsstock.Open "insert into stock select * from " + mtempstock, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
        
        'StockOs
        rsstock.CursorLocation = adUseClient
        rsstock.Open "select * from " + mtempstock, frmmain.cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsstock.EOF = False Then
           rspurch.CursorLocation = adUseServer
           rspurch.Open "select * from stockos where 1=2", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
           rsstock.MoveFirst
           Do Until rsstock.EOF
              With rspurch
                   .AddNew
                   .Fields("Srl") = rsstock.Fields("Srl")
                   .Fields("Sno") = rsstock.Fields("Sno")
                   .Fields("CurrName") = rsstock.Fields("CurrName")
                   .Fields("CurrRate") = rsstock.Fields("CurrRate")
                   .Fields("DocDate") = rsstock.Fields("DocDate")
                   .Fields("Code") = rsstock.Fields("Code")
                   .Fields("Qty") = rsstock.Fields("Qty")
                   .Fields("Rate") = rsstock.Fields("Rate")
                   .Fields("Disc") = rsstock.Fields("Disc")
                   .Fields("Amt") = rsstock.Fields("Amt")
                   .Fields("Party") = rsstock.Fields("Party")
                   .Fields("Store") = rsstock.Fields("Store")
                   .Fields("MainType") = rsstock.Fields("MainType")
                   .Fields("SubType") = rsstock.Fields("SubType")
                   .Fields("Type") = rsstock.Fields("Type")
                   .Fields("Prefix") = rsstock.Fields("Prefix")
                   .Fields("OrdNumber") = rsstock.Fields("OrdNUmber")
                   .Fields("Narr") = rsstock.Fields("Narr")
                   .Fields("NotInStock") = rsstock.Fields("NotinStock")
                   .Fields("Branch") = rsstock.Fields("Branch")
                   .Fields("PerUnit") = rsstock.Fields("PerUnit")
                   .Fields("zQty") = rsstock.Fields("Zqty")
                   .Fields("Unit") = rsstock.Fields("Unit")
                   .Fields("DiscAmt") = rsstock.Fields("DiscAmt")
                   .Fields("ChlnNumber") = rsstock.Fields("ChlnNumber")
                   .Fields("RatePer") = rsstock.Fields("RatePer")
                   .Fields("Batch") = rsstock.Fields("Batch")
                   .Fields("ExpDate") = rsstock.Fields("ExpDate")
                   .Fields("MfgDate") = rsstock.Fields("MfgDate")
                   .Fields("MRP") = rsstock.Fields("MRP")
                   .Fields("ChlnDate") = rsstock.Fields("ChlnDate")
                   .Fields("OrdDate") = rsstock.Fields("OrdDate")
                   .Fields("NewRate") = rsstock.Fields("NewRate")
                   .Fields("QCQty") = rsstock.Fields("QCQty")
                   .Fields("OnHold") = rsstock.Fields("OnHold")
                   .Fields("PolicyR") = rsstock.Fields("PolicyR")
                   .Fields("PolicyC") = rsstock.Fields("PolicyC")
                   .Fields("PolicyE") = rsstock.Fields("PolicyE")
                   .Fields("PolicyQ") = rsstock.Fields("PolicyQ")
                   .Fields("AddTax2") = rsstock.Fields("AddTax2")
                   .Fields("SalesMan") = rsstock.Fields("Salesman")
                   .Fields("TaxCode") = rsstock.Fields("TaxCode")
                   .Fields("TaxAmt") = rsstock.Fields("TaxAmt")
                   .Fields("AddTax") = rsstock.Fields("AddTax")
                   .Fields("SurCharge") = rsstock.Fields("Surcharge")
                   .Fields("Cess") = rsstock.Fields("Cess")
                   .Fields("Taxable") = rsstock.Fields("Taxable")
                   .Fields("WasteFlag") = rsstock.Fields("WasteFlag")
                   .Fields("ExciseAs") = rsstock.Fields("ExciseAs")
                   .Fields("ActualQty") = rsstock.Fields("ActualQty")
                   .Fields("AcceptedQty") = rsstock.Fields("AcceptedQty")
                   .Fields("RejectedQty") = rsstock.Fields("RejectedQty")
                   .Fields("Reason") = rsstock.Fields("Reason")
                   .Fields("CrPeriod") = rsstock.Fields("CrPeriod")
                   .Fields("ProcessStage") = rsstock.Fields("ProcessStage")
                   .Fields("OrdAnnex") = rsstock.Fields("OrdAnnex")
                   .Fields("ChlnAnnex") = rsstock.Fields("ChlnAnnex")
                   .Fields("Wt") = rsstock.Fields("Wt")
                   .Fields("PendingWt") = rsstock.Fields("PendingWt")
                   .Fields("Stocktran") = rsstock.Fields("StockTran")
                   .Fields("Pending") = rsstock.Fields("Pending")
                   .Fields("Qty2") = rsstock.Fields("Qty2")
                   .Fields("Unit2") = rsstock.Fields("Unit2")
                   .Fields("RateOn") = rsstock.Fields("RateOn")
                   .Fields("Audited") = rsstock.Fields("Audited")
                   .Fields("WONumber") = rsstock.Fields("WONumber")
                   .Fields("InvoiceQty") = rsstock.Fields("InvoiceQty")
                   .Fields("ReasonCode") = rsstock.Fields("ReasonCode")
                   .Fields("TouchValue") = rsstock.Fields("Touchvalue")
                   .Fields("Authorise") = rsstock.Fields("Authorise")
                   .Fields("AuthIds") = rsstock.Fields("AuthIds")
                   .Fields("Discount") = rsstock.Fields("Discount")
                   .Fields("NewRateEntry") = rsstock.Fields("NewRateEntry")
                   .Fields("NewRateLink") = rsstock.Fields("NewRateLink")
                   .Fields("QCRequire") = rsstock.Fields("QCRequire")
                   .Fields("PolicyD") = rsstock.Fields("PolicyD")
                   .Fields("PolicyT") = rsstock.Fields("PolicyT")
                   .Fields("PolicyS") = rsstock.Fields("PolicyS")
                   .Fields("HoldReason") = rsstock.Fields("HoldReason")

                   .Fields("QtyEqsn") = rsstock.Fields("QtyEqsn")
                   .Fields("QCDone") = rsstock.Fields("QcDone")
                   .Fields("AgreementNumber") = rsstock.Fields("AgreementNumber")
                   .Fields("HWSerial") = rsstock.Fields("HWSerial")
                   .Fields("Factor") = rsstock.Fields("Factor")
                   .Fields("zQty1") = rsstock.Fields("Zqty1")
                   .Fields("zQty2") = rsstock.Fields("Zqty2")
                   .Fields("zQty3") = rsstock.Fields("ZQty3")
                   .Fields("FirstSno") = rsstock.Fields("FirstSno")
                   .Fields("PolicyH") = rsstock.Fields("PolicyH")
                   .Fields("HWSERIAL2") = rsstock.Fields("HWSerial2")
                   .Fields("ChgPer1") = rsstock.Fields("ChgPer1")
                   .Fields("ChgAmt1") = rsstock.Fields("ChgAmt1")
                   .Fields("ChgPer2") = rsstock.Fields("ChgPer2")
                   .Fields("ChgAmt2") = rsstock.Fields("ChgAmt2")
                   .Fields("ChgPer3") = rsstock.Fields("ChgPer3")
                   .Fields("ChgAmt3") = rsstock.Fields("ChgAmt3")
                   .Fields("ChgPer4") = rsstock.Fields("ChgPer4")
                   .Fields("ChgAmt4") = rsstock.Fields("ChgAmt4")
                   .Fields("ChgPer5") = rsstock.Fields("ChgPer5")
                   .Fields("ChgAmt5") = rsstock.Fields("ChgAmt5")
                   .Fields("EnteredBy") = rsstock.Fields("EnteredBy")
                   rsallocation.CursorLocation = adUseClient
                   rsallocation.Open "select name from allocations group by name", frmmain.cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
                   If rsallocation.EOF = False Then
                      rsallocation.MoveFirst
                      Do Until rsallocation.EOF
                         .Fields("X" + rsallocation.Fields("name")) = rsstock.Fields("X" + rsallocation.Fields("name"))
                         rsallocation.MoveNext
                      Loop
                   End If
                   rsallocation.Close
                   .Update
                   If rsstock.Fields("QcRequire") = True Then stockqcsave
              End With
              rsstock.MoveNext
           Loop
           rspurch.Close
        End If
        rsstock.Close
        
        'StockExcise
        Call excise.savedata(gyearcode, "PR", "IC", mtype, mprefix, msrl, Trim(Str(mtouchvalue)), Trim(Str(mqty)), Trim(Str(mqty2)), txtchlnnumber.text, mtempstock, IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0)))
        
        'Addon Update
        Call addon.savedata(gyearcode, "PR", "IC", mtype, mprefix, msrl, Trim(Str(mtouchvalue)), datedoc.mdocdate)
        Call prodaddon.savedata(gyearcode, "PR", "IC", mtype, mprefix, msrl, Trim(Str(mtouchvalue)), datedoc.mdocdate)
        
        'AuditTrail
        msqlstr = "inert into AuditTrail"
        msqlstr = msqlstr + " (TouchValue,Ids,EntryDate,Type,Prefix,Srl,Docdate,Amt,Branch,CompCode,Opmode,Party,OptionName,WorkStation,Authorise,AuthIds,HWSerial) Values"
        msqlstr = msqlstr + " (" + Trim(Str(mtouchvalue)) + ",'" + guser + "','" + mtouchdate + "','" + mtype + "','" + mprefix + "','" + msrl + "','" + mdate + "'," + Trim(Str(Val(txtbillamt.text))) + ",'" + gbranch + "','001','" + entrymode + "','" + cmbparty.text + "','" + frmpurchase.Caption + "','','A00','" + guser + "','" + ghwserial + "')"
        
        frmmain.cnndatabase.CommitTrans
        
        Call lastserialupdate(gyearcode, mtype, mprefix, msrl, Trim(Str(mtouchvalue)), "A00", guser, guser)
        
        'Nullvalue update
        Call nullvalueupd("select * from purchase where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'")
        Call nullvalueupdloop("select * from stock where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'")
        Call nullvalueupdloop("select * from stockos where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'")
        Call nullvalueupdloop("select * from stockqc where yearcode='" + gyearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'")
        
        
        'Pending Quantity Update in pickfrom table
        Dim mpickfield As String
        If mpickfrom = "ordersstk" Then
           mpickfield = "ordnumber"
        End If
        rsstock.CursorLocation = adUseServer
        rsstock.Open "select " + mpickfield + ",isnull(sum(qty),0) as qty from " + mtempstock + " where ordnumber<>'' group by " + mpickfield, frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rsstock.EOF = False Then
           rsstock.MoveFirst
           Do Until rsstock.EOF
              msqlstr = "update " + mpickfrom + " set pending=pending-" + Trim(Str(rsstock.Fields("qty"))) + " where yearcode+type+prefix+sno+srl='" + rsstock.Fields(mpickfield) + "'"
              rspurch.CursorLocation = adUseServer
              rspurch.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
              rsstock.MoveNext
           Loop
        End If
        rsstock.Close
              
        If entrymode = "Edit" Then
           Unload frmpurchase
        Else
           rsstock.CursorLocation = adUseServer
           rsstock.Open "delete from " + mtempstock, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
           gridprod.Rows = 1
           gridprod.Rows = 2
           gridprod.FixedRows = 1
           msrl = txtsrl.text
           Call txtboxtextblank(frmpurchase)
           txtlastsrl.text = msrl
        End If
End Function
Private Function stockqcsave()
        Dim rsqc As New ADODB.Recordset
        rsqc.CursorLocation = adUseServer
        rsqc.Open "select * from stockqc where 1=2", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
        With rsqc
             .AddNew
             .Fields("QtySno") = 1
             .Fields("YearCode") = rsstock.Fields("YearCode")
             .Fields("Sno") = rsstock.Fields("Sno")
             .Fields("DocDate") = rsstock.Fields("DocDate")
             .Fields("Qty") = rsstock.Fields("Qty")
             .Fields("QtyType") = "A"
             .Fields("Store") = rsstock.Fields("Store")
             .Fields("SubType") = rsstock.Fields("SubType")
             .Fields("Prefix") = rsstock.Fields("Prefix")
             .Fields("Branch") = rsstock.Fields("Branch")
             .Fields("Qty2") = rsstock.Fields("Qty2")
             .Fields("Unit2") = rsstock.Fields("Unit2")
             .Fields("Reason") = rsstock.Fields("Reason")
             .Fields("Authorise") = rsstock.Fields("Authorise")
             .Fields("SelfCertified") = 0
             .Fields("Srl") = rsstock.Fields("Srl")
             .Fields("Code") = rsstock.Fields("Code")
             .Fields("MainType") = rsstock.Fields("MainType")
             .Fields("Type") = rsstock.Fields("Type")
             .Fields("Unit") = rsstock.Fields("Unit")
             .Fields("TouchValue") = rsstock.Fields("TouchValue")
             .Fields("AuthIds") = rsstock.Fields("AuthIds")
             .Fields("QCNarr") = ""
             .Fields("HWSerial") = rsstock.Fields("HWSerial")
             .Fields("WONumber") = rsstock.Fields("WONumber")
             .Fields("Factor") = rsstock.Fields("Factor")
             .Fields("FirstSno") = rsstock.Fields("FirstSno")
             .Fields("QtyEqsn") = rsstock.Fields("QtyEqsn")
             .Fields("Batch") = rsstock.Fields("Batch")
             .Fields("HWSERIAL2") = rsstock.Fields("HWSERIAL2")
             .Fields("EnteredBy") = rsstock.Fields("EnteredBy")
             rsallocation.CursorLocation = adUseClient
             rsallocation.Open "select name from allocations group by name", frmmain.cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
             If rsallocation.EOF = False Then
                rsallocation.MoveFirst
                Do Until rsallocation.EOF
                   .Fields("X" + rsallocation.Fields("name")) = rsstock.Fields("X" + rsallocation.Fields("name"))
                   rsallocation.MoveNext
                Loop
             End If
             rsallocation.Close
             .Update
        End With
        rsqc.Close
End Function
Private Function repeatrecord(xsno As String)
        rsstock.CursorLocation = adUseClient
        rsstock.Open "select * from " + mtempstock + " where sno='" + xsno + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsstock.EOF = False Then
           rspurch.CursorLocation = adUseServer
           rspurch.Open "select * from " + mtempstock + " where 1=2", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
           msno = Trim(Str(Val(findvalue("select max(sno) as sno from " + mtempstock, "sno"))))
           msno = findsno(msno)
           For i = 1 To Val(txtrecord.text)
               With rspurch
                    .AddNew
                    .Fields("yearcode") = rsstock.Fields("yearcode")
                    .Fields("yearcode") = rsstock.Fields("yearcode")
                    .Fields("subtype") = rsstock.Fields("subtype")
                    .Fields("type") = rsstock.Fields("type")
                    .Fields("prefix") = rsstock.Fields("prefix")
                    .Fields("srl") = rsstock.Fields("srl")
                    .Fields("branch") = rsstock.Fields("branch")
                    .Fields("sno") = msno
                    .Fields("code") = rsstock.Fields("code")
                    .Fields("QCRequire") = rsstock.Fields("QCRequire")
                    
                    .Fields("currname") = rsstock.Fields("currname")
                    .Fields("currrate") = rsstock.Fields("currrate")
                    .Fields("docdate") = rsstock.Fields("docdate")
                    .Fields("qty") = rsstock.Fields("qty")
                    .Fields("qty2") = rsstock.Fields("qty2")
                    .Fields("unit") = rsstock.Fields("unit")
                    .Fields("perunit") = rsstock.Fields("perunit")
                    .Fields("rate") = rsstock.Fields("rate")
                    .Fields("disc") = rsstock.Fields("disc")
                    .Fields("discamt") = rsstock.Fields("discamt")
                    .Fields("amt") = rsstock.Fields("amt")
                    .Fields("unitrate") = rsstock.Fields("unitrate")
                    
                    .Fields("store") = rsstock.Fields("store")
                    .Fields("ordnumber") = rsstock.Fields("ordnumber")
                    .Fields("narr") = rsstock.Fields("narr")
                    .Fields("notinstock") = rsstock.Fields("notinstock")
                    .Fields("branch") = rsstock.Fields("branch")
                    .Fields("zqty") = rsstock.Fields("zqty")
                    .Fields("chlnnumber") = rsstock.Fields("chlnnumber")
                    .Fields("rateper") = rsstock.Fields("rateper")
                    .Fields("batch") = rsstock.Fields("batch")
                    .Fields("mfgdate") = rsstock.Fields("mfgdate")
                    .Fields("mrp") = rsstock.Fields("mrp")
                    .Fields("expdate") = rsstock.Fields("expdate")
                    .Fields("chlndate") = rsstock.Fields("chlndate")
                    .Fields("exciseas") = rsstock.Fields("exciseas")
                    .Fields("taxable") = rsstock.Fields("taxable")
                    .Fields("acceptedqty") = rsstock.Fields("acceptedqty")
                    .Fields("pending") = rsstock.Fields("pending")
                    .Fields("qty2") = rsstock.Fields("qty2")
                    .Fields("unit2") = rsstock.Fields("unit2")
                    .Fields("invoiceqty") = rsstock.Fields("invoiceqty")
                    .Fields("authorise") = rsstock.Fields("authorise")
                    .Fields("authids") = rsstock.Fields("authids")
                    .Fields("prodate") = rsstock.Fields("prodate")
                    .Fields("HWSerial") = rsstock.Fields("HWSerial")
                    .Fields("HWSerial2") = rsstock.Fields("HWSerial2")
                    .Fields("cancelled") = rsstock.Fields("cancelled")
                    .Fields("firstsno") = rsstock.Fields("firstsno")
                    For x = 1 To gridallocation.Rows - 1
                        .Fields("X" + gridallocation.TextMatrix(x, 0)) = rsstock.Fields("X" + gridallocation.TextMatrix(x, 0))
                    Next
                    .Update
                    Call prodaddon.blankrecordadd("@D", "PR", "IC", mtype, mprefix, msrl, msno, rsstock.Fields("code"))
                    msno = findsno(msno)
               End With
           Next
           rspurch.Close
        End If
        rsstock.Close
        sptotamtcalc
        billamtcalc
        Call griddataentrysetting("DATEENTRY - INWARD CHALLAN", msqlstr, gridprod)
End Function
Private Sub txtsrl_Change()
        txtsrl.text = ""
End Sub
Private Function doctypedefaultvar()
        Dim rstrtype As New ADODB.Recordset
        rstrtype.CursorLocation = adUseClient
        rstrtype.Open "select * from doctypes where code='" + mtype + "' and branch='" + gbranch + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rstrtype.EOF = False Then
           cmbexciseper.ListIndex = rstrtype.Fields("exciseas")
        End If
        rstrtype.Close
End Function
