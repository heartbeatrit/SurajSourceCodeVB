VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmpurchase 
   BackColor       =   &H00C0FFFF&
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
   Begin nApplication.printdoc printdoc 
      Height          =   3735
      Left            =   5640
      TabIndex        =   124
      Top             =   2160
      Visible         =   0   'False
      Width           =   5175
      _extentx        =   9128
      _extenty        =   6588
   End
   Begin VB.TextBox LBLCURRATE 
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
      Left            =   8160
      TabIndex        =   123
      Text            =   "Text1"
      Top             =   720
      Width           =   735
   End
   Begin nApplication.addon prodaddon 
      Height          =   5055
      Left            =   1080
      TabIndex        =   115
      Top             =   9480
      Visible         =   0   'False
      Width           =   7935
      _extentx        =   13996
      _extenty        =   8916
   End
   Begin nApplication.docno docno 
      Height          =   2175
      Left            =   9240
      TabIndex        =   114
      Top             =   8160
      Visible         =   0   'False
      Width           =   3015
      _extentx        =   5318
      _extenty        =   3836
   End
   Begin nApplication.Excise Excise 
      Height          =   6615
      Left            =   13080
      TabIndex        =   113
      Top             =   2280
      Visible         =   0   'False
      Width           =   9375
      _extentx        =   16536
      _extenty        =   11668
   End
   Begin nApplication.addon addon 
      Height          =   5055
      Left            =   120
      TabIndex        =   112
      Top             =   10320
      Visible         =   0   'False
      Width           =   7935
      _extentx        =   13996
      _extenty        =   8916
   End
   Begin VB.Frame frameproduct 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   7215
      Left            =   2280
      TabIndex        =   51
      Top             =   240
      Visible         =   0   'False
      Width           =   10455
      Begin VB.TextBox TxtAdvLicNo 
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
         Locked          =   -1  'True
         TabIndex        =   131
         Top             =   4560
         Width           =   4935
      End
      Begin VB.ComboBox cmbperunit 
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
         Left            =   6360
         TabIndex        =   125
         Tag             =   "PROD"
         Top             =   120
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.ComboBox lblunit1 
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
         Left            =   6840
         TabIndex        =   120
         Tag             =   "PROD"
         Top             =   2520
         Visible         =   0   'False
         Width           =   735
      End
      Begin nApplication.numtxt txtactqty1 
         Height          =   375
         Left            =   5520
         TabIndex        =   119
         Top             =   3000
         Width           =   1215
         _extentx        =   2143
         _extenty        =   661
      End
      Begin nApplication.numtxt txtactqty 
         Height          =   375
         Left            =   2040
         TabIndex        =   118
         Top             =   3000
         Width           =   1335
         _extentx        =   2355
         _extenty        =   661
      End
      Begin nApplication.numtxt txtqty1 
         Height          =   375
         Left            =   5520
         TabIndex        =   117
         Top             =   2520
         Width           =   1215
         _extentx        =   2143
         _extenty        =   661
      End
      Begin nApplication.numtxt txtQty 
         Height          =   375
         Left            =   2040
         TabIndex        =   116
         Top             =   2520
         Width           =   1335
         _extentx        =   2355
         _extenty        =   661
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
         TabIndex        =   82
         Tag             =   "PROD"
         Top             =   6480
         Width           =   1815
      End
      Begin VB.Frame framerepeat 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   2040
         TabIndex        =   79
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
            TabIndex        =   80
            Top             =   80
            Width           =   495
         End
         Begin VB.Shape Shape3 
            Height          =   495
            Left            =   0
            Top             =   0
            Width           =   2055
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
            TabIndex        =   81
            Top             =   120
            Width           =   1215
         End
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
         TabIndex        =   78
         Tag             =   "PROD"
         Text            =   "Text2"
         Top             =   5100
         Width           =   1215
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
         TabIndex        =   77
         Tag             =   "PROD"
         Text            =   "Text1"
         Top             =   5100
         Width           =   1695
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
         TabIndex        =   76
         Tag             =   "PROD"
         Text            =   "Text1"
         Top             =   3600
         Width           =   1575
      End
      Begin VB.TextBox txtordnumber 
         Height          =   375
         Left            =   6360
         TabIndex        =   75
         Top             =   7200
         Visible         =   0   'False
         Width           =   375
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
         TabIndex        =   74
         Tag             =   "PROD"
         Top             =   6480
         Width           =   1095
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
         TabIndex        =   73
         Tag             =   "PROD"
         Top             =   6480
         Width           =   1335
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
         Height          =   360
         Left            =   2040
         TabIndex        =   72
         Tag             =   "PROD"
         Top             =   240
         Width           =   1095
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
         TabIndex        =   71
         Tag             =   "PROD"
         Top             =   1920
         Width           =   4695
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
         Picture         =   "frmpurchase.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   70
         Tag             =   "PROD"
         Top             =   6480
         Width           =   975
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
         Picture         =   "frmpurchase.frx":020A
         Style           =   1  'Graphical
         TabIndex        =   69
         Tag             =   "PROD"
         Top             =   6480
         Width           =   975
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
         TabIndex        =   68
         Tag             =   "PROD"
         Top             =   1080
         Visible         =   0   'False
         Width           =   1500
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
         TabIndex        =   67
         Tag             =   "PROD"
         Top             =   840
         Width           =   3015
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
         TabIndex        =   66
         Tag             =   "PROD"
         Top             =   1320
         Width           =   5415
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
         TabIndex        =   65
         Tag             =   "PROD"
         Text            =   "Text12"
         Top             =   2520
         Visible         =   0   'False
         Width           =   735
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
         TabIndex        =   64
         Tag             =   "PROD"
         Text            =   "Text14"
         Top             =   3000
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.CheckBox chkrateon 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   7680
         TabIndex        =   63
         Top             =   2600
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.CheckBox chkactrateon 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   7680
         TabIndex        =   62
         Top             =   3000
         Visible         =   0   'False
         Width           =   195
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
         TabIndex        =   61
         Tag             =   "PROD"
         Text            =   "Text19"
         Top             =   3600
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
         TabIndex        =   60
         Tag             =   "PROD"
         Text            =   "Text20"
         Top             =   3600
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
         TabIndex        =   59
         Tag             =   "PROD"
         Text            =   "Text21"
         Top             =   4080
         Width           =   1335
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
         TabIndex        =   58
         Tag             =   "PROD"
         Text            =   "Text22"
         Top             =   4080
         Width           =   1215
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
         TabIndex        =   57
         Tag             =   "PROD"
         Text            =   "Text23"
         Top             =   4080
         Width           =   1575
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
         TabIndex        =   56
         Tag             =   "PROD"
         Text            =   "Text24"
         Top             =   4560
         Width           =   1695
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
         TabIndex        =   55
         Tag             =   "PROD"
         Text            =   "frmpurchase.frx":064C
         Top             =   5640
         Width           =   5415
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
         Locked          =   -1  'True
         TabIndex        =   54
         Text            =   "Text11"
         Top             =   2520
         Width           =   1095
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
         Locked          =   -1  'True
         TabIndex        =   53
         Text            =   "Text12"
         Top             =   3000
         Visible         =   0   'False
         Width           =   1095
      End
      Begin nApplication.datecontrol datemfg 
         Height          =   375
         Left            =   8520
         TabIndex        =   52
         Top             =   5100
         Width           =   1695
         _extentx        =   2990
         _extenty        =   661
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridallocation 
         Height          =   1695
         Left            =   7680
         TabIndex        =   111
         Tag             =   "PROD"
         Top             =   600
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   2990
         _Version        =   393216
         BackColor       =   16777215
         FixedRows       =   0
         RowHeightMin    =   350
         BackColorFixed  =   8454143
         BackColorBkg    =   12648447
         GridColorFixed  =   8454143
         GridColorUnpopulated=   12648447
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
      Begin VB.Label Label36 
         BackStyle       =   0  'Transparent
         Caption         =   "Adv. Lic No."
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
         TabIndex        =   130
         Top             =   4560
         Width           =   1215
      End
      Begin VB.Label lblCRate 
         BackStyle       =   0  'Transparent
         Caption         =   "1"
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
         Left            =   6600
         TabIndex        =   127
         Top             =   600
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblRate 
         BackStyle       =   0  'Transparent
         Caption         =   "1"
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
         Left            =   6480
         TabIndex        =   126
         Top             =   720
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Shape Shape1 
         Height          =   7215
         Left            =   0
         Top             =   0
         Width           =   10455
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
         TabIndex        =   108
         Top             =   5100
         Width           =   1095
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
         TabIndex        =   107
         Top             =   5100
         Width           =   1575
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
         TabIndex        =   106
         Top             =   5100
         Width           =   1455
      End
      Begin VB.Line Line11 
         X1              =   0
         X2              =   10440
         Y1              =   5520
         Y2              =   5520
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
         TabIndex        =   105
         Top             =   3600
         Width           =   1215
      End
      Begin VB.Label lblactoperator 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Height          =   345
         Left            =   5160
         TabIndex        =   104
         Top             =   3000
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lbloperator 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Height          =   350
         Left            =   5160
         TabIndex        =   103
         Top             =   2520
         Visible         =   0   'False
         Width           =   255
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
         TabIndex        =   102
         Top             =   240
         Width           =   855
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
         TabIndex        =   101
         Top             =   840
         Width           =   1575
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
         TabIndex        =   100
         Top             =   1320
         Width           =   1575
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
         TabIndex        =   99
         Top             =   1920
         Width           =   1695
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
         TabIndex        =   98
         Top             =   240
         Width           =   1935
      End
      Begin VB.Line Line6 
         X1              =   0
         X2              =   10440
         Y1              =   6360
         Y2              =   6360
      End
      Begin VB.Line Line7 
         X1              =   0
         X2              =   10440
         Y1              =   2400
         Y2              =   2400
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
         TabIndex        =   97
         Top             =   2520
         Width           =   1335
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
         TabIndex        =   96
         Top             =   3600
         Width           =   855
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
         TabIndex        =   95
         Top             =   3000
         Width           =   1935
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
         TabIndex        =   94
         Top             =   3600
         Width           =   1815
      End
      Begin VB.Line Line8 
         X1              =   0
         X2              =   11295
         Y1              =   3480
         Y2              =   3480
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
         TabIndex        =   93
         Top             =   4080
         Width           =   855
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
         TabIndex        =   92
         Top             =   4080
         Width           =   1095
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
         TabIndex        =   91
         Top             =   4080
         Width           =   1575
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
         TabIndex        =   90
         Top             =   4560
         Width           =   1695
      End
      Begin VB.Line Line9 
         X1              =   0
         X2              =   10440
         Y1              =   5000
         Y2              =   5000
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
         TabIndex        =   89
         Top             =   2520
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
         TabIndex        =   88
         Top             =   3000
         Width           =   615
      End
      Begin VB.Label lblunit11 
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
         TabIndex        =   87
         Top             =   2520
         Visible         =   0   'False
         Width           =   615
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
         TabIndex        =   86
         Top             =   3000
         Visible         =   0   'False
         Width           =   615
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
         TabIndex        =   85
         Top             =   5640
         Width           =   1695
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
         TabIndex        =   84
         Top             =   2520
         Width           =   855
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
         TabIndex        =   83
         Top             =   3000
         Visible         =   0   'False
         Width           =   855
      End
   End
   Begin VB.ComboBox cmbBuyer 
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
      Left            =   240
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   49
      Top             =   -1320
      Visible         =   0   'False
      Width           =   4455
   End
   Begin VB.TextBox txtexciseamt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   3000
      TabIndex        =   47
      Tag             =   "EXCISE"
      Top             =   7800
      Width           =   1695
   End
   Begin VB.TextBox txtnarr 
      Height          =   735
      Left            =   600
      TabIndex        =   45
      Text            =   "Text1"
      Top             =   9960
      Width           =   3615
   End
   Begin VB.TextBox txtcrperiod 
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
      Left            =   12000
      TabIndex        =   44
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
      Height          =   615
      Left            =   5040
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   8280
      Width           =   855
   End
   Begin VB.TextBox txtroundoff 
      Height          =   285
      Left            =   7080
      TabIndex        =   39
      Top             =   7440
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton cmdprodadd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&New Entry"
      Enabled         =   0   'False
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
      Top             =   4800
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
      Top             =   4800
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
      Top             =   4800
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
      Height          =   615
      Left            =   8040
      Picture         =   "frmpurchase.frx":0B37
      Style           =   1  'Graphical
      TabIndex        =   35
      Tag             =   "SAVE"
      ToolTipText     =   "Exit "
      Top             =   8280
      Width           =   855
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
      Height          =   615
      Left            =   6120
      Picture         =   "frmpurchase.frx":10B3
      Style           =   1  'Graphical
      TabIndex        =   34
      Tag             =   "SAVE"
      Top             =   8280
      Width           =   855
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
      Height          =   615
      Left            =   7080
      Picture         =   "frmpurchase.frx":14F5
      Style           =   1  'Graphical
      TabIndex        =   33
      Tag             =   "SAVE"
      Top             =   8280
      Width           =   855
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
      Height          =   615
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   8280
      Width           =   855
   End
   Begin VB.CommandButton cmdpickorder 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Pick From Order"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   3960
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   8280
      Width           =   855
   End
   Begin VB.TextBox txtbillamt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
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
      Locked          =   -1  'True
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
      Left            =   7680
      TabIndex        =   28
      Text            =   "Text9"
      Top             =   6720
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
      Left            =   7680
      TabIndex        =   27
      Text            =   "Text8"
      Top             =   6360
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
      Top             =   6000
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
      Top             =   6360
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
      Top             =   6720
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
      Left            =   7680
      TabIndex        =   23
      Text            =   "Text4"
      Top             =   6000
      Width           =   1575
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridprod 
      Height          =   2895
      Left            =   360
      TabIndex        =   14
      Top             =   1800
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   5106
      _Version        =   393216
      RowHeightMin    =   400
      BackColorFixed  =   8454143
      BackColorBkg    =   12648447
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
      MaxLength       =   25
      TabIndex        =   13
      Text            =   "Text3"
      Top             =   1200
      Width           =   1335
   End
   Begin nApplication.datecontrol datechallan 
      Height          =   375
      Left            =   8160
      TabIndex        =   12
      Top             =   1200
      Width           =   1695
      _extentx        =   2990
      _extenty        =   661
   End
   Begin VB.ComboBox cmbexciseper 
      Enabled         =   0   'False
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
      TabIndex        =   10
      Text            =   "cmbparty"
      Top             =   240
      Width           =   6975
   End
   Begin VB.TextBox txtsrl 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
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
      Enabled         =   0   'False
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
   Begin nApplication.datecontrol datedoc 
      Height          =   375
      Left            =   2160
      TabIndex        =   7
      Top             =   240
      Width           =   1695
      _extentx        =   2990
      _extenty        =   661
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
      Left            =   7680
      Style           =   2  'Dropdown List
      TabIndex        =   48
      Top             =   5520
      Width           =   1215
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
      Left            =   9000
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   21
      Top             =   5520
      Width           =   3615
   End
   Begin VB.TextBox txtValue 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFC0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1440
      TabIndex        =   128
      Top             =   6120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridCharges 
      Height          =   2295
      Left            =   120
      TabIndex        =   129
      Top             =   5400
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   4048
      _Version        =   393216
      BackColor       =   16777215
      Cols            =   5
      FixedCols       =   3
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   "Fld|Heading             |    |   Amt.      |     Value      "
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
      _Band(0).Cols   =   5
   End
   Begin VB.Label LblCurrName 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "INR"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   7440
      TabIndex        =   122
      Top             =   720
      Width           =   330
   End
   Begin VB.Label Label41 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "/"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   7905
      TabIndex        =   121
      Top             =   720
      Width           =   105
   End
   Begin VB.Label lblmfg2 
      Alignment       =   2  'Center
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
      Left            =   10920
      TabIndex        =   110
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Label Label40 
      BackStyle       =   0  'Transparent
      Caption         =   "/"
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
      Left            =   10560
      TabIndex        =   109
      Top             =   4920
      Width           =   135
   End
   Begin VB.Label lblBuyer 
      BackStyle       =   0  'Transparent
      Caption         =   "Buyer"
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
      Left            =   -600
      TabIndex        =   50
      Top             =   -1320
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Label Label38 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Amount"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   46
      Top             =   7800
      Width           =   2775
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
      Left            =   10680
      TabIndex        =   43
      Top             =   1200
      Width           =   1095
   End
   Begin VB.Label lblmfg 
      Alignment       =   2  'Center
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
      Left            =   9120
      TabIndex        =   42
      Top             =   4920
      Width           =   1215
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
      Left            =   7800
      TabIndex        =   41
      Top             =   4920
      Width           =   1095
   End
   Begin VB.Line Line10 
      X1              =   0
      X2              =   13045.3
      Y1              =   8160
      Y2              =   8160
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
      X2              =   13045.3
      Y1              =   7230
      Y2              =   7230
   End
   Begin VB.Line Line4 
      X1              =   5797.912
      X2              =   5797.912
      Y1              =   5280
      Y2              =   8160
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
      Left            =   9600
      TabIndex        =   22
      Top             =   6720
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
      Left            =   9600
      TabIndex        =   20
      Top             =   6000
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
      Left            =   9600
      TabIndex        =   19
      Top             =   6360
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
      Left            =   6240
      TabIndex        =   18
      Top             =   6720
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
      Left            =   6240
      TabIndex        =   17
      Top             =   6360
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
      Left            =   6240
      TabIndex        =   16
      Top             =   6000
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
      Left            =   6240
      TabIndex        =   15
      Top             =   5520
      Width           =   1215
   End
   Begin VB.Line Line3 
      X1              =   0
      X2              =   13045.3
      Y1              =   5280
      Y2              =   5280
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
    Dim mRowSel As Integer
     
    Public mEqAmtAdd1 As String, mEQAmtLess1 As String
    Public mAss As String
    Public mAuthoReq As String
    Public mEQTaxAdd1 As String, mEQTaxLess1 As String
    Public mEQExcAdd1 As String, mEQExcLess1 As String
    Public mEqAmtAdd2 As String, mEQAmtLess2 As String
    Public mEQTaxAdd2 As String, mEQTaxLess2 As String
    Public mEQExcAdd2 As String, mEQExcLess2 As String
    Public mEqAmtAdd3 As String, mEQAmtLess3 As String
    Public mEQTaxAdd3 As String, mEQTaxLess3 As String
    Public mEQExcAdd3 As String, mEQExcLess3 As String
    Public mEqAmtAdd4 As String, mEQAmtLess4 As String
    Public mEQTaxAdd4 As String, mEQTaxLess4 As String
    Public mEQExcAdd4 As String, mEQExcLess4 As String
    Public mEqAmtAdd5 As String, mEQAmtLess5 As String
    Public mEQTaxAdd5 As String, mEQTaxLess5 As String
    Public mEQExcAdd5 As String, mEQExcLess5 As String
    Public mEqAmtAdd6 As String, mEQAmtLess6 As String
    Public mEQTaxAdd6 As String, mEQTaxLess6 As String
    Public mEQExcAdd6 As String, mEQExcLess6 As String
    Public mRateon As String
    Public mTempStock As String
    Public Entrymode As String
    Public mMainType As String
    Public msubtype As String
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    Public mTempItemAddon As String
    Public rscharges As New ADODB.Recordset
    Public mCharge1 As String, mCharge2 As String, mCharge3 As String, mCharge4 As String, mCharge5 As String, mCharge6 As String
    Public mVal1 As String, mVal2 As String, mval3 As String, mVal4 As String, mval5 As String, mVal6 As String
    Dim msqlstr As String, n As Integer
    Dim rsPurch As New ADODB.Recordset, mBasic As Currency, mTaxable As Currency
    Dim rsStock As New ADODB.Recordset
    Dim rsAllocation As New ADODB.Recordset
    Dim rsAddon As New ADODB.Recordset
    Dim rsTax As New ADODB.Recordset
    Dim entrymodep As String
    Dim conn As New ADODB.Connection
    Dim mRow As Integer, mCol As Integer
    
    Dim mColSel As Integer
    Dim mSno As String
    Dim i As Integer
    Dim x As Integer
    Dim mx As Integer
    Dim mGodown As String
    Dim mDefGodown As String
    Dim mpartycode As String
    Dim mCrDays As String
    Dim mPickFrom As String
    Dim mItemCarr As Boolean
    Dim mSalesman As String
    Dim mStore As String, mTempAlloc As String
    Dim mBatchReq As String
    Public mentryflag  As String
    Public mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign1 As New ADODB.Recordset, rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency, mtable As String
    Dim mTableStk As String
Private Sub addon_addonaccept()
    addon.Visible = False
    Call lockcontroltagwise(frmpurchase, True, "")
End Sub

Private Sub addon_addondiscard()
    addon.Visible = False
    Call lockcontroltagwise(frmpurchase, True, "")
End Sub

Private Sub cmballocation_Click()
    rsAllocation.CursorLocation = adUseClient
    rsAllocation.Open "select * from allocations where name='" + gridallocation.TextMatrix(mRow, 0) + "' and Dft='" + cmballocation.text + "'", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsAllocation.EOF = False Then
        If rsAllocation.Fields("RelatedTo") <> "" Then
            Dim mrelatedto  As String
            Dim mrelatedto1 As String
            mrelatedto = rsAllocation.Fields("RelatedTo")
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
    rsAllocation.Close
End Sub

Private Sub cmballocation_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        gridallocation.TextMatrix(mRow, 1) = cmballocation.text
        cmballocation.Visible = False
        If mRow = gridallocation.Rows - 1 Then
            cmbgodown.SetFocus
            Exit Sub
        End If
        If mRow < gridallocation.Rows - 1 Then
            mRow = mRow + 1
            gridallocation.RowSel = mRow
            gridallocation.ColSel = 1
            gridallocation.Row = mRow
            gridallocation_Click
        End If
    End If
End Sub

Private Sub cmbexciseper_Click()
'    If cmbexciseper.text <> "None" Then
'    '    lblBuyer.Visible = True: cmbBuyer.Visible = True
'        cmdexcise.Enabled = True
'    Else
'    '    lblBuyer.Visible = False: cmbBuyer.Visible = False
'        cmdexcise.Enabled = False
'    End If
End Sub

Private Sub cmbexciseper_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtchlnnumber.SetFocus
End Sub

Private Sub cmbgodown_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtQty.SetFocus
End Sub

Private Sub cmbitemcode_Click()
    'If KeyAscii = 13 Then
        Dim mItem As String
        mItem = FindValue("Select IsNull(Name,'') From ItemMaster where Code='" + cmbitemcode.text + "'")
        If mItem <> "" Then
            cmbitemname.text = mItem
            lblunit.Caption = FindValue("Select IsNull(Unit,'') From ItemMaster where Code='" + cmbitemcode.text + "'")
            Call unitconversionfind(cmbitemcode.text, lblunit.Caption, lblunit1, txtfactor, lbloperator, txtqty1)
            allocationsetingrid
            
            If gridallocation.Rows <> 0 And gridallocation.Cols <> 0 Then
               gridallocation.Row = 0
               gridallocation.RowSel = 0
               gridallocation_Click
            Else
               cmbgodown.SetFocus
            End If
            If FindValue("Select IsNull(Secondunit,'') From ItemMaster where Code='" + cmbitemcode.text + "'") = True Then
                txtqty1.Visible = False
                txtqty1.text = 0
            End If
            FrmItemAddon.mItemCode = cmbitemcode.text
            FrmItemAddon.mSno = txtsno.text
            FrmItemAddon.SetData
       End If
    'End If
End Sub

Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Dim mItem As String
        mItem = FindValue("Select IsNull(Name,'') From ItemMaster where Code='" + cmbitemcode.text + "'")
        If mItem <> "" Then
            cmbitemname.text = mItem
            lblunit.Caption = FindValue("Select IsNull(Unit,'') From ItemMaster where Code='" + cmbitemcode.text + "'")
            Call unitconversionfind(cmbitemcode.text, lblunit.Caption, lblunit1, txtfactor, lbloperator, txtqty1)
            allocationsetingrid
            If gridallocation.Rows <> 0 And gridallocation.Cols <> 0 Then
               gridallocation.Row = 0
               gridallocation.RowSel = 0
               gridallocation_Click
            Else
               cmbgodown.SetFocus
            End If
            If FindValue("Select IsNull(Secondunit,'') From ItemMaster where Code='" + cmbitemcode.text + "'") = True Then
                txtqty1.Visible = False
                txtqty1.text = 0
            End If
            FrmItemAddon.mItemCode = cmbitemcode.text
            FrmItemAddon.mSno = txtsno.text
            FrmItemAddon.SetData
       End If
    End If
End Sub

Private Sub cmbmachine_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdprodadd.SetFocus
End Sub

Private Sub cmbitemname_Click()
    cmbitemcode.text = FindValue("Select IsNull(Code,'') From ItemMaster where Name='" + cmbitemname.text + "'")
    cmbitemcode_KeyPress 13
End Sub

Private Sub cmbparty_Click()
    Dim rsmaster As New ADODB.Recordset
    rsmaster.CursorLocation = adUseClient
    mpartycode = FindValue("select code from master where name='" + cmbparty.text + "'")
    'mCrDays = Findvalue("Select CrPeriod from Address Where Code = '" + mpartycode + "'")
    
    rsmaster.Open "select * from address where Code = '" + mpartycode + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsmaster.EOF = False Then
        'mpartycode = rsmaster.Fields("code")
        mSalesman = rsmaster.Fields("salesman")
        txtcrperiod.text = FindValue("Select Top 1 Crperiod from address where code= '" + mpartycode + "' Order by Crperiod Desc")
    End If
    rsmaster.Close
End Sub

Private Sub cmbparty_KeyPress(KeyAscii As Integer)
   ' If KeyAscii = 13 Then 'cmbexciseper.SetFocus
End Sub

Private Sub cmbtaxcode_LostFocus()
    txttax.text = "0"
    txtsurcharge.text = "0"
    txtaddtax.text = "0"
    Dim rsTax1 As New ADODB.Recordset
    rsTax1.CursorLocation = adUseClient
    rsTax1.Open "Select * from taxmaster where Code='" + cmbtaxcode.text + "'", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsTax1.EOF = False Then
        ComboDataSelect cmbtaxname, ""
        ComboDataSelect cmbtaxname, rsTax1.Fields("Name")
        If rsTax1!Pct <> 0 Then txttax.text = Round(Val(txttaxable.text) * rsTax1.Fields("pct") / 100, 0)
        If rsTax1!SurCharge <> 0 Then txtsurcharge.text = Round(Val(txttaxable.text) * rsTax1.Fields("surcharge") / 100, 0)
        If rsTax1!AddTax <> 0 Then txtaddtax.text = Round(Val(txttaxable.text) * rsTax1.Fields("addtax") / 100, 0)
    End If
    rsTax1.Close
    billamtcalc
End Sub

Private Sub cmbtaxname_click()
    txttax.text = "0"
    txtsurcharge.text = "0"
    txtaddtax.text = "0"
    Dim rstax2 As New ADODB.Recordset
    rstax2.CursorLocation = adUseClient
    rstax2.Open "Select * from taxmaster where name='" + cmbtaxname.text + "'", CnnDatabase, adOpenStatic, adLockReadOnly
    If rstax2.EOF = False Then
        ComboDataSelect cmbtaxcode, rstax2.Fields("code")
        If rstax2!Pct <> 0 Then txttax.text = Round(Val(txttaxable.text) * rstax2.Fields("pct") / 100, 0)
        If rstax2!SurCharge <> 0 Then txtsurcharge.text = Round(Val(txttaxable.text) * rstax2.Fields("surcharge") / 100, 0)
        If rstax2!AddTax <> 0 Then txtaddtax.text = Round(Val(txttaxable.text) * rstax2.Fields("addtax") / 100, 0)
    End If
    rstax2.Close
    billamtcalc
End Sub

Private Sub cmdaccept_Click()
    If cmbitemcode.text = "" Then
        cmbitemcode.SetFocus
        Exit Sub
    End If
    cmbexciseper.Enabled = False
    If cmbitemname.text = "" Then
        cmbitemname.SetFocus
        Exit Sub
    End If
'    If TxtAdvLicNo.text = "" Then
'        TxtAdvLicNo.SetFocus
'        Exit Sub
'    End If
    If cmbgodown.text = "" Then
        cmbgodown.SetFocus
        Exit Sub
    End If
    
    If Val(txtQty.text) = 0 Or Val(txtactqty.text) = 0 Then
        MsgBox "Dear " + gUser + ", Qty. or Actual recvd. qty not accept zero.", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mQtyTolerance As Double
    If FindValue("Select Isnull(OrdTolerance,0) From Itemmaster Where Code='" + cmbitemcode.text + "'") <> 0 Then
        mQtyTolerance = Val(txtordqty.text) * FindValue("Select Isnull(OrdTolerance,0) From Itemmaster Where Code='" + cmbitemcode.text + "'") / 100
    Else
        mQtyTolerance = 0
    End If
    
    If Val(txtQty.text) > Val(txtordqty.text) + Val(mQtyTolerance) Then
        MsgBox "Dear " + gUser + ", Qty not allowed more than Order Qty", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If Round(Val(FindValue("Select Isnull(Sum(Qty),0) from " + mTempStock + " Where OrdNumber = '" + txtordnumber.text + "' And Sno  <> '" + txtsno.text + "'") + Val(txtQty.text)), 0) > Round(Val(FindValue("Select Isnull(Sum(Pending),0) from Ordersstk Where Branch = '" + gBranch + "' And YearCode+Type+Prefix+Sno+Srl = '" + txtordnumber.text + "'")) + Val(mQtyTolerance), 0) Then
        MsgBox "Dear " + gUser + ", Total Entered quantity greater than order pending qty.", vbOKOnly + vbInformation
        Exit Sub
    End If
    If lblunit.Caption = "" Then
        MsgBox "Dear " + gUser + ", Please check product unit not select proper", vbOKOnly + vbInformation
        Exit Sub
    End If
    If txtbatch.text = "" And InStr(1, "IOP IPD IPI MOG OSG SOG TOG OLG POG", gType) = 0 Then
        MsgBox "Dear " + gUser + ", Blank Heat number not allowed", vbOKOnly + vbInformation
        Exit Sub
    End If
    If FrmItemAddon.CheckValidations() = False Then Exit Sub
    
'        Set rsStock = Nothing
'        rsStock.Open "Select StockSerial,isnull(Sum(Qty),0) as Qty,isnull(Sum(Amt),0) as Amt From " + mTempStock + " Where StockSerial<>'' And StockSerial<> 'Duty Drawback' and StockSerial='" + TxtAdvLicNo.text + "' and Sno<>'" + txtsno.text + "' Group By StockSerial", CnnDatabase, adOpenKeyset, adLockReadOnly
'        If rsStock.EOF <> True Then
'            Do While rsStock.EOF <> True
'                Dim mLicQty As String, mLicImpQty As String, mLicOD As String, mQtyImp As String
'                Dim mLicImpValue As String, mImpValue As String, mLicImportedAmt As String
'                Dim mRs As New ADODB.Recordset, mLicUSD As String, ImpCurrRate As String, EligableImp As String
'                mRs.Open "Select OD,sum(Qty) as LicQty,Sum(QtyImp) as QtyImp,Sum(AmtImpInr) as AmtImp,Sum(AmtINR) as Amt,Sum(AmtUSD) as AmtUSD,ImpCurrRate From  AdvanceLic Where LicNo='" + rsStock!StockSerial + "' Group by OD,ImpCurrRate", CnnDatabase, adOpenKeyset
'                If mRs.EOF <> True Then
'                    mLicQty = mRs!licQty
'                    mLicOD = mRs!OD
'                    mQtyImp = mRs!QtyImp
'                    mImpValue = mRs!AmtImp
'                    mLicImpValue = mRs!Amt
'                    mLicUSD = mRs!AmtUSD
'                    ImpCurrRate = mRs!ImpCurrRate
'                End If
'                mRs.Close
'                'mLicQty = FindValue("Select Sum(Qty) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                'mLicOD = FindValue("Select OD From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                'mQtyImp = FindValue("Select Sum(QtyImp) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                'mQtyImp = FindValue("Select Sum(QtyImp) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                Dim mLicImpAmt As String
'                If mLicImpValue <> "" Then
'                    If Val(mLicOD) >= 42 Then
'                       ' EligableImp = Round(mLicQty * 135 / 100, 2)
'                        mLicImpAmt = Round(mLicImpValue * 86.95 / 100, 2)
'                       ' mLicImportedAmt = Round(EligableImp * ImpCurrRate, 0)
'                    Else
'                       ' EligableImp = Round(mLicQty * 118 / 100, 2)
'                        mLicImpAmt = Round(mLicImpValue * 86.95 / 100, 2)
'                       ' mLicImportedAmt = Round(EligableImp * ImpCurrRate, 0)
'                    End If
'                End If
'
'                If Val(mImpValue) + Val(txtprodamt.text) > Val(mLicImpAmt) Then
'                    MsgBox "Amt not allow more than License Allowed Amt Lic No is " + rsStock!StockSerial + "", vbOKOnly + vbCritical
'                    rsStock.Close
'                    Exit Sub
'                Else
'                    'CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + " + rsStock!Qty + " Where LicNo ='" + rsStock!StockSerial + "'"
'                End If
'                If mLicQty <> "" Then
'                    If Val(mLicOD) >= 42 Then
'                        mLicImpQty = Round(mLicQty * 135 / 100, 2)
'                    Else
'                        mLicImpQty = Round(mLicQty * 118 / 100, 2)
'                    End If
'                End If
'                If Val(mQtyImp) + Val(txtQty.text) > Val(mLicImpQty) Then
'                    MsgBox "Qty not allow more than License Allowed qty Lic No is " + rsStock!StockSerial + "", vbOKOnly + vbCritical
'                    rsStock.Close
'                    Exit Sub
'                Else
'                    'CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + " + rsStock!Qty + " Where LicNo ='" + rsStock!StockSerial + "'"
'                End If
'                rsStock.MoveNext
'            Loop
'        Else
'           ' Dim mRs As New ADODB.Recordset
'                mRs.Open "Select OD,sum(Qty) as LicQty,isnull((Select sum(Qty) from Stock Where Branch='HO' ANd Subtype='IC' and StockSerial=AdvanceLic.LicNo),0) as QtyImp,isnull((Select sum(Qty*Rate) from Stock Where Branch='HO' ANd Subtype='IC' and StockSerial=AdvanceLic.LicNo),0) as AmtImp,Sum(AMtINR) as Amt,Sum(AmtUSD) as AmtUSD,ImpCurrRate From  AdvanceLic Where LicNo='" + TxtAdvLicNo.text + "' and Licno<> 'Duty Drawback' Group by OD,ImpCurrRate,LicNo", CnnDatabase, adOpenKeyset
'                If mRs.EOF <> True Then
'                    mLicQty = mRs!licQty
'                    mLicOD = mRs!OD
'                    mQtyImp = mRs!QtyImp
'                    mImpValue = mRs!AmtImp
'                    mLicImpValue = mRs!Amt
'                    mLicUSD = mRs!AmtUSD
'                    ImpCurrRate = mRs!ImpCurrRate
'                End If
'                mRs.Close
'                'Dim mLicImpAmt As String
'
'                    If mLicImpValue <> "" Then
'                    If Val(mLicOD) >= 42 Then
'                      '  EligableImp = Round(mLicQty * 135 / 100, 2)
'                        mLicImpAmt = Round(mLicImpValue * 86.95 / 100, 2)
'                      '  mLicImportedAmt = Round(EligableImp * ImpCurrRate, 0)
'                    Else
'                       ' EligableImp = Round(mLicQty * 118 / 100, 2)
'                        mLicImpAmt = Round(mLicImpValue * 86.95 / 100, 2)
'                       ' mLicImportedAmt = Round(EligableImp * ImpCurrRate, 0)
'                    End If
'                End If
'                If Val(mImpValue) + Val(txtprodamt.text) > Val(mLicImpAmt) Then
'                    MsgBox "Amt not allow more than License Allowed Amt Lic No is " + TxtAdvLicNo.text + "", vbOKOnly + vbCritical
'                    'rsStock.Close
'                    Exit Sub
'                Else
'                    'CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + " + rsStock!Qty + " Where LicNo ='" + rsStock!StockSerial + "'"
'                End If
'                If mLicQty <> "" Then
'                    If Val(mLicOD) >= 42 Then
'                        mLicImpQty = Round(mLicQty * 135 / 100, 2)
'                    Else
'                        mLicImpQty = Round(mLicQty * 118 / 100, 2)
'                    End If
'                End If
'                If Val(mQtyImp) + Val(txtQty.text) > Val(mLicImpQty) Then
'                    MsgBox "Qty not allow more than License Allowed qty Lic No is " + TxtAdvLicNo.text + "", vbOKOnly + vbCritical
'                    Exit Sub
'                Else
'                End If
'
'        End If
'        rsStock.Close
    
    
    
    
    mGodown = FindValue("select code from stores where name='" + cmbgodown.text + "' AND branch='" + gBranch + "'")
    rsStock.CursorLocation = adUseClient
    If entrymodep = "Add" Then
        rsStock.Open "select * from " + mTempStock + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        rsStock.AddNew
        NullValueChange rsStock
    Else
        rsStock.Open "select * from " + mTempStock + " where type='" + mtype + "' and srl='" + msrl + "' and sno='" + txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        If rsStock.EOF = True Then
            rsStock.Close
            rsStock.CursorLocation = adUseClient
            rsStock.Open "select * from " + mTempStock, CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            rsStock.AddNew
            NullValueChange rsStock
        End If
    End If
    With rsStock
        NullValueChange rsStock
        .Fields("yearcode") = gYearcode
        .Fields("maintype") = "PR"
        .Fields("subtype") = "IC"
        .Fields("type") = mtype
        .Fields("prefix") = mprefix
        .Fields("srl") = msrl
        .Fields("branch") = gBranch
        .Fields("sno") = txtsno.text
        .Fields("code") = cmbitemcode.text
        .Fields("QCDone") = 1
        .Fields("QcRequire") = 0
        .Fields("notinstock") = 0
        If FindValue("Select IsNull(Name,'') From ItemMaster where Code='" + cmbitemcode.text + "'") <> "" Then
            .Fields("QCRequire") = FindValue("Select QAReqd From ItemMaster where Code='" + cmbitemcode.text + "'")
            If !QCRequire Then
                .Fields("QCDone") = 0
                .Fields("NotInStock") = 1
            End If
        End If
        .Fields("currname") = LblCurrName.Caption
        .Fields("currrate") = Val(LBLCURRATE.text)
        .Fields("docdate") = datedoc.mDocDate
        .Fields("qty") = Val(txtactqty.text)
        'Added by ritesh on date 24-Jul-2013
        Dim Altunit As String
        Altunit = ""
        Altunit = FindValue("Select isnull(SecondUnit,0) From ItemMaster where Code='" + cmbitemcode.text + "'")
        If Altunit = True Then
            .Fields("qty2") = Val(txtactqty1.text)
        Else
            .Fields("qty2") = 0
        End If
        
        .Fields("unit") = lblunit.Caption
        .Fields("perunit") = cmbperunit.text
        '.Fields("rateon") = IIf(mRateon = "", IIf(chkrateon.Value = 1, 1, 0), mRateon)
        .Fields("rateon") = IIf(chkrateon.Value = 1, 1, 0)
        .Fields("Rate") = Val(lblRate.Caption)
        .Fields("disc") = Val(txtdisc.text)
        .Fields("discamt") = Val(txtdiscamt.text)
        .Fields("amt") = Val(txtprodamt.text) * Val(LBLCURRATE.text)
        .Fields("unitrate") = Val(txtrate.text) * Val(LBLCURRATE.text)
        .Fields("store") = IIf(mGodown <> "", mGodown, "000001")
        .Fields("ordnumber") = IIf(txtordnumber.text <> "", txtordnumber.text, "")
        .Fields("narr") = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
        .Fields("branch") = gBranch
        .Fields("zqty") = Trim(Str(Val(txtQty.text)))
        .Fields("chlnnumber") = ""
        .Fields("rateper") = Val(txtrateper.text)
        .Fields("batch") = IIf(txtbatch.text <> "", txtbatch.text, "")
        .Fields("mfgdate") = datedoc.mDocDate
        .Fields("mrp") = Val(txtmrp.text)
        .Fields("expdate") = datedoc.mDocDate
        .Fields("chlndate") = datedoc.mDocDate
        .Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
        .Fields("taxable") = Val(txtprodamt.text)
        .Fields("acceptedqty") = Val(txtactqty.text)
        .Fields("pending") = Val(txtQty.text)
        'Dim Altunit As String
        Altunit = ""
        Altunit = FindValue("Select isnull(SecondUnit,0) From ItemMaster where Code='" + cmbitemcode.text + "'")
        If Altunit = True Then
            .Fields("qty2") = Val(txtqty1.text)
            .Fields("unit2") = IIf(lblunit1.Visible = True, lblunit1.text, "")
        Else
            .Fields("qty2") = 0
            .Fields("unit2") = ""
        End If
        .Fields("invoiceqty") = Val(txtQty.text)
        .Fields("authorise") = "A01"
        .Fields("authids") = gUser
        .Fields("prodate") = datedoc.mDocDate
        .Fields("HWSerial") = gHWSerial
        .Fields("HWSerial2") = gHWSerial2
        .Fields("cancelled") = 0
        .Fields("firstsno") = 0
        If FindValue("Select IsNull(NonStock,0) From DocTypes where Code='" + .Fields("Type") + "' And branch = '" + gBranch + "'") = True Then
            .Fields("NotInStock") = 1
        End If
        For i = 0 To gridallocation.Rows - 1
            .Fields("X" + gridallocation.TextMatrix(i, 0)) = IIf(gridallocation.TextMatrix(i, 1) <> "", gridallocation.TextMatrix(i, 1), "")
        Next
        !cRate = Val(lblCRate.Caption)
        !UnitRate = Val(txtrate.text) * Val(LBLCURRATE.text)
        !Perunit = cmbperunit.text
        .Fields("stockserial") = TxtAdvLicNo.text
        .Update
    End With
    rsStock.Close
    sptotamtcalc
    Excise.ExciseCalc
    Call Excise.getassesableamt(Val(GridCharges.TextMatrix(1, 4)))
    cmbtaxname_click
    billamtcalc
    
    gridprod.ColWidth(0) = 0
        
    If mItemCarr = True Then
        If FindValue("Select IsNull(Sno,'') from " + mTempItemAddon + " where Sno='" + txtsno.text + "'") = "" Then
            cmdcarry.Tag = FindValue("Select Top 1 IsNull(Sno,'') from " + mTempItemAddon + " where Sno<>'" + txtsno.text + "' Order by Sno Desc")
            If cmdcarry.Tag <> "" Then FrmItemAddon.CopyRecordOfSno cmdcarry.Tag, txtsno.text
        End If
    End If
    
    If Val(txtrecord.text) = 0 Then
        'Call prodaddon.TempSaveData("PR", "IC", mtype, mprefix, msrl, txtsno.Text, cmbitemcode.Text)
        
        lblmfg.Caption = FindValue("select isnull(sum(qty),0) as qty from " + mTempStock)
        lblmfg2.Caption = FindValue("select isnull(sum(qty2),0) as qty2 from " + mTempStock)
         
        msqlstr = " from " + mTempStock + " as a"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=a.code"
        msqlstr = msqlstr + " inner join stores on stores.code=a.store and stores.branch=a.branch"
        msqlstr = msqlstr + " order by a.sno"
        Call griddataentrysetting("DATEENTRY - INWARD CHALLAN", msqlstr, gridprod)
        gridprod.TopRow = mRowSel
        If mItemCarr = True Then
            mItemCarr = False
            pendingordcalc
            txtsno.text = FindSno(gridprod.TextMatrix(gridprod.Rows - 1, 1))
            If Val(txtQty.text) > Val(txtordqty.text) Then
                MsgBox "Dear " + gUser + ", Total Entered quantity greater than order qty.", vbOKOnly + vbInformation
                Exit Sub
            End If
        Else
            Call lockcontroltagwise(frmpurchase, True, "")
            frameproduct.Visible = False
            mItemCarr = False
            If entrymodep = "Add" Then cmdprodadd.SetFocus
        End If
    Else
        mItemCarr = False
        If entrymodep = "Edit" Then Call repeatrecord(txtsno.text)
        Call lockcontroltagwise(frmpurchase, True, "")
        frameproduct.Visible = False
    End If
    
    lblmfg.Caption = FindValue("select isnull(sum(qty),0) as qty from " + mTempStock)
    lblmfg2.Caption = FindValue("select isnull(sum(qty2),0) as qty2 from " + mTempStock)
         
        msqlstr = " from " + mTempStock + " as a"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=a.code"
        msqlstr = msqlstr + " inner join stores on stores.code=a.store and stores.branch=a.branch"
        msqlstr = msqlstr + " order by a.sno"
        Call griddataentrysetting("DATEENTRY - INWARD CHALLAN", msqlstr, gridprod)
    mItemCarr = False
    txtbillamt.Enabled = False
    cmbexciseper.Locked = True
    
    If cmbexciseper.text = "None" Then
        cmdexcise.Enabled = False
    Else
        cmdexcise.Enabled = True
    End If
    gridprod.TopRow = mRowSel
End Sub

Private Sub cmdaddon_Click()
    On Error Resume Next
        'addon.Top = (frmpurchase.Height - addon.Height) / 2
        'addon.Left = (frmpurchase.Width - addon.Width) / 2
        'addon.Visible = True
    FrmAddon.Show vbModal
End Sub

Private Sub cmdcancel_Click()
    DeleteData mTempAlloc, ""
    If UCase(gEntrymode) = "ADD" Then
        cmbparty.Enabled = True
        cmbexciseper.Enabled = False
    End If
End Sub
Private Sub cmdcarry_Click()
    If txtbatch.text = "" Then
        MsgBox "Dear " + gUser + ", Blank Heat number not allowed", vbOKOnly + vbInformation
        Exit Sub
    End If
    mItemCarr = True
    'txtbatch.text = ""
    cmdcarry.Tag = txtsno.text
    cmdaccept_Click
    txtbatch.text = ""
End Sub
Private Sub cmddiscard_Click()
    frameproduct.Visible = False
    Call lockcontroltagwise(frmpurchase, True, "")
    cmdprodadd.SetFocus
End Sub
Private Sub cmdexcise_Click()
    If cmbexciseper.text = "Entry" Then
        Excise.Top = (frmpurchase.Height - Excise.Height) / 2
        Excise.Left = (frmpurchase.Width - Excise.Width) / 2
        Excise.Visible = True
        Excise.ExciseCalc
        Call Excise.getassesableamt(Val(GridCharges.TextMatrix(1, 4)))
    End If
End Sub
Private Sub cmdexit_Click()
    Set rsStock = Nothing
    rsStock.CursorLocation = adUseClient
    rsStock.Open "drop table " + mTempStock, CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    addon.deletetempfile
    Unload frmpickdata
    Unload FrmItemAddon
    Unload FrmAddon
    Unload frmpurchase
    Unload frmmain
End Sub
Private Sub cmdpickorder_Click()
    If cmbparty.text = "" Then
        cmbparty.SetFocus
        MsgBox "Dear User, Please select party name first", vbOKOnly + vbInformation
        Exit Sub
    End If
    mpartycode = FindValue("select code from master where flag='L' and name='" + cmbparty.text + "'")
    If mpartycode <> "" Then
        mPickFrom = "ordersstk"
        frmpickdata.mPickType = ""
        frmpickdata.mrepstr = " from ordersstk as a"
        frmpickdata.mrepstr = frmpickdata.mrepstr + " inner join master on master.code=a.party"
        frmpickdata.mrepstr = frmpickdata.mrepstr + " inner join itemmaster on itemmaster.code=a.code"
        frmpickdata.mrepstr = frmpickdata.mrepstr + " where a.party='" + mpartycode + "' and a.pending>0 and closeflag=0 And Cancflag = 0 And A.BRanch = '" + gBranch + "'"
        frmpickdata.mrepstr = frmpickdata.mrepstr + " order by a.docdate,a.srl,a.sno"
        frmpickdata.mrepcode = "PICKDATA - PURCHASE ORDER"
        frmpickdata.mFormOpen = "frmpurchase"
        frmpickdata.lblheading.Caption = "Pick From Order"
        frmpickdata.Show
    End If
End Sub
Private Sub cmdprodadd_Click()
    Call FrmItemAddon.BlankGrid
    Call lockcontroltagwise(frmpurchase, False, "")
    entrymodep = "Add"
    frameproduct.Top = (frmpurchase.Height - frameproduct.Height) / 2
    frameproduct.Left = (frmpurchase.Width - frameproduct.Width) / 2
    frameproduct.Visible = True
    Call txtboxtextblanktagwise(frmpurchase, "PROD")
    mSno = gridprod.TextMatrix(gridprod.Rows - 1, 1)
    txtsno.text = FindSno(mSno)
    txtrateper.text = "1"
    txtrecord.text = ""
    If mStore <> "" Then cmbgodown.text = mStore
    cmbitemcode.SetFocus
End Sub

Private Sub cmdprodaddon_Click()
    On Error Resume Next
    'Call lockcontroltagwise(frmpurchase, False, "PROD")
    'prodaddon.Top = (frmpurchase.Height - prodaddon.Height) / 2
    'prodaddon.Left = (frmpurchase.Width - prodaddon.Width) / 2
    'prodaddon.Visible = True
    'prodaddon.mSno = txtsno.Text
    With FrmItemAddon
        .mItemCode = cmbitemcode.text
        .mSno = txtsno.text
        .LblASno.Caption = txtsno.text
        .SetData
        .mQty = Val(txtQty.text)
        .mQty2 = Val(txtqty1.text)
        .mAllocStr = AllocationValue
        .mAllocWithUpdate = ""
        .Show vbModal
        If .mUpdateQty <> 0 Then txtQty.text = .mUpdateQty
        If .mUpdateQty2 <> 0 Then txtqty1.text = .mUpdateQty2
        If .mAllocWithUpdate <> "" Then
            Dim mArr() As String
            mArr() = Split(UCase(.mAllocWithUpdate), "^")
            If gridallocation.Rows <> 0 Then
                For i = 0 To UBound(mArr)
                    For n = 0 To gridallocation.Rows - 1
                        If InStr(mArr(i), UCase(gridallocation.TextMatrix(n, 0))) <> 0 Then
                            gridallocation.TextMatrix(n, 1) = Mid(mArr(i), InStr(mArr(i), "~") + 1)
                        End If
                    Next
                Next
            End If
        End If
    End With
End Sub

Private Sub cmdprodchange_Click()
    mRowSel = gridprod.RowSel
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from " + mTempStock + " where type+sno='" + mtype + gridprod.TextMatrix(mRowSel, 1) + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        entrymodep = "Edit"
        With rsStock
            txtsno.text = .Fields("sno")
            cmbitemcode.text = .Fields("code")
            txtactqty.GetData .Fields("qty")
            Dim Altunit As String
            Altunit = FindValue("Select isnull(SecondUnit,0) From ItemMaster where Code='" + .Fields("code") + "'")
            If Altunit = True Then
                txtactqty1.GetData .Fields("qty2")
            Else
                txtactqty1.GetData 0
            End If
            
            lblunit.Caption = .Fields("unit")
            chkrateon.Value = IIf(rsStock.Fields("Rateon") = 1, 1, 0)
            mRateon = rsStock.Fields("rateon")
            lblRate.Caption = rsStock.Fields("Rate")
            lblCRate.Caption = rsStock.Fields("CRate")
            'If mRateon = "1" Then
            txtrate.text = .Fields("UnitRate") / Val(.Fields("Currrate"))
            
            'Else
            '    If UCase(rsStock.Fields("CurrName")) <> "INR" Then
            '        txtrate.text = .Fields("UnitRate") / Val(.Fields("Currrate"))
            '    Else
            '        txtrate.text = .Fields("UnitRate") / Val(.Fields("Currrate"))
            '    End If
            'End If
            
            If FindValue("Select LockRate From DocTypes Where Code = '" + gType + "'  And Branch = '" + gBranch + "'") = True Then
                txtrate.Locked = True
            Else
                txtrate.Locked = False
            End If
            TxtAdvLicNo.text = .Fields("StockSerial")
            txtdisc.text = .Fields("disc")
            txtdiscamt.text = .Fields("discamt")
            If UCase(rsStock.Fields("CurrName")) <> "INR" Then
                txtamt.text = .Fields("amt")
                txtprodamt.text = .Fields("amt")
            Else
                txtamt.text = .Fields("amt")
                txtprodamt.text = .Fields("amt")
            End If
            mGodown = FindValue("select name from stores where code='" + .Fields("store") + "' and branch='" + gBranch + "'")
            If mGodown <> "" Then ComboDataSelect cmbgodown, mGodown
            If FindValue("Select LockStore From DocTypes Where Code = '" + gType + "'  And Branch = '" + gBranch + "'") = True Then
                cmbgodown.Locked = True
                cmbgodown.Enabled = False
            Else
                cmbgodown.Locked = False
                cmbgodown.Enabled = True
            End If
            If FindValue("Select LockAMt From DocTypes Where Code = '" + gType + "'  And Branch = '" + gBranch + "'") = True Then
                txtamt.Locked = True
                txtprodamt.Locked = True
            Else
                txtamt.Locked = False
                txtprodamt.Locked = False
            End If
            If FindValue("Select LockUnits From DocTypes Where Code = '" + gType + "'  And Branch = '" + gBranch + "'") = True Then
                lblunit1.Locked = True
                lblunit1.Enabled = False
            Else
                lblunit1.Locked = False
                lblunit1.Enabled = True
            End If
            txtordnumber.text = .Fields("ordnumber")
            txtprodnarr.text = .Fields("narr")
            txtrateper.text = .Fields("rateper")
            txtbatch.text = .Fields("batch")
            Call datemfg.getdate(.Fields("mfgdate"))
            txtmrp.text = .Fields("mrp")
            txtactqty.GetData .Fields("acceptedqty")
            txtQty.GetData .Fields("pending")
            
            Altunit = FindValue("Select isnull(SecondUnit,0) From ItemMaster where Code='" + .Fields("code") + "'")
            If Altunit = True Then
                txtqty1.GetData .Fields("qty2")
                lblunit1.Visible = True
            Else
                txtqty1.GetData 0
                lblunit1.Visible = False
            End If
            lblunit1.text = .Fields("unit2")
            cmbperunit.text = .Fields("Perunit")
            txtQty.GetData .Fields("invoiceqty")
            txtbatch.text = .Fields("Batch")
            TxtAdvLicNo.text = .Fields("Stockserial")
            
            If UCase(gEntrymode) <> "ADD" Then txtordqty.text = FindValue("Select Round(ISnull(Qty,0),2) From ORdersstk Where YearCode+Type+Prefix+Sno+srl = '" + rsStock.Fields("OrdNumber") + "' And branch = '" + gBranch + "'")
            
            txtordqty.Visible = True
            If FindValue("Select IsNull(Name,'') from ItemMaster Where Code='" + cmbitemcode.text + "'") <> "" Then
                cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster Where Code='" + cmbitemcode.text + "'")
'                Call UnitConvertion(cmbitemcode.text, lblunit.Caption, lblunit1, txtfactor, lbloperator, txtqty1)
                allocationsetingrid
            End If
            
            For i = 0 To gridallocation.Rows - 1
                gridallocation.TextMatrix(i, 1) = .Fields("X" + gridallocation.TextMatrix(i, 0))
            Next
            pendingordcalc
            
            If Trim(.Fields("ordnumber")) <> "" Then
                cmbitemcode.Enabled = False
                cmbitemname.Enabled = False
            End If
       End With
    End If
    rsStock.Close
    
    frameproduct.Top = (frmpurchase.Height - frameproduct.Height) / 2
    frameproduct.Left = (frmpurchase.Width - frameproduct.Width) / 2
    frameproduct.Visible = True
End Sub

Private Sub cmdproddelete_Click()
    If gridprod.RowSel = 0 Then Exit Sub
    If Val(FindValue("Select Count(*) From " + mTempStock + " where Sno='" + gridprod.TextMatrix(gridprod.Row, 1) + "'")) <> 0 Then
        If gridprod.Rows = 2 And gridprod.TextMatrix(1, 1) = "" Then
            gridprod.Rows = 1: gridprod.Rows = 2: gridprod.FixedRows = 1
        Else
            CnnDatabase.Execute "Delete From " + mTempItemAddon + " Where Sno='" + gridprod.TextMatrix(gridprod.RowSel, 1) + "'"
            CnnDatabase.Execute "Delete From " + mTempStock + " Where Sno='" + gridprod.TextMatrix(gridprod.RowSel, 1) + "'"
            If gridprod.RowSel <> 1 Then gridprod.RemoveItem gridprod.RowSel
            If gridprod.RowSel = 1 Then gridprod.TextMatrix(1, 1) = ""
        End If
    End If
    Call griddataentrysetting("DATEENTRY - INWARD CHALLAN", msqlstr, gridprod)
    lblmfg.Caption = FindValue("select isnull(sum(qty),0) as qty from " + mTempStock)
    lblmfg2.Caption = FindValue("select isnull(sum(qty2),0) as qty2 from " + mTempStock)
    pendingordcalc
    sptotamtcalc
    billamtcalc
End Sub

Private Sub cmdrepeation_Click()
    If framerepeat.Visible = True Then
        framerepeat.Visible = False
    Else
        framerepeat.Visible = True
    End If
End Sub

Private Sub cmdsave_Click()
    If cmdsave.Caption = "Print" Then
        PrintTransaction
        'cmdexit_Click
        Exit Sub
    End If
    If UCase(cmdsave.Caption) = "DELETE" Then
        DeleteTransaction
        Exit Sub
    End If
    If gridprod.Rows = 1 Then
        MsgBox "Dear " + gUser + ", No product detail entered", vbOKOnly + vbInformation
        Exit Sub
    End If
    If cmbparty.text = "" Then
        cmbparty.SetFocus
        Exit Sub
    End If
    ''Added on 27-jun-2012 by ritesh
    If FindValue("Select Isnull(Code,'') from Master where Name = '" + cmbparty.text + "'") = "" Then
        MsgBox "Dear " + gUser + ", Partyname not found", vbOKOnly + vbInformation
        cmbparty.SetFocus
        Exit Sub
    End If
    If txtchlnnumber.text = "" Then
        MsgBox "Dear " + gUser + ", Please Enter Challan Number", vbOKOnly + vbInformation
        txtchlnnumber.SetFocus
        Exit Sub
    End If
    If UCase(Entrymode) = "ADD" Then
        Dim ChkBillNo As String
        Dim ChkParty As String
        ChkParty = FindValue("select code from master where name='" + cmbparty.text + "'")
        ChkBillNo = FindValue("Select isnull(BillNumber,'') From Purchase where subtype='" + gSubtype + "' and Code='" + ChkParty + "' and yearcode='" + gYearcode + "' and BillNumber='" + txtchlnnumber.text + "'")
        If txtchlnnumber.text = ChkBillNo Then
            MsgBox "Dear " + gUser + ", Duplicate Bill Number... Can't Accept", vbOKOnly + vbInformation
            txtchlnnumber.SetFocus
            Exit Sub
        End If
    End If
    'Added for Bill Number Length  By Ritesh on 01-Feb-2012
    If Len(txtchlnnumber.text) > 25 Then
        txtchlnnumber.SetFocus
        MsgBox "Dear " + gUser + ", Chlnnumber's length is too long", vbOKOnly + vbInformation
        Exit Sub
    End If
    If cmbtaxcode.text = "" Or cmbtaxname.text = "" Then
        MsgBox "Dear " + gUser + ", Tax Code or Name not accept blank", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If cmbBuyer.Visible = True And cmbBuyer.text = cmbparty.text Then
        MsgBox "Dear " + gUser + ", and Party with same name not allowed.", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If FrmAddon.CheckValidations() = False Then Exit Sub
    
    If UCase(Entrymode) = "ADD" Then
        'docno.mtype = gType
        ''docno.getdefaultvar
        'Call docno.getdocno(datedoc.mDocDate, gType, "lastserial")
        'msrl = docno.msrl
        'txtlastsrl.text = msrl
        'If docno.mvauto = "N" Then
        '    docno.Top = (frmpurchase.Height - docno.Height) / 2
        '    docno.Left = (frmpurchase.Width - docno.Width) / 2
        '    docno.Visible = True
        'Else
        '    mprefix = docno.mprefix
        '    SaveData
        'End If
        Dim mYearCode As String
        mYearCode = gYearcode
        mprefix = getprefix("M", datedoc.mDocDate)
        TxtSrl.text = Val(FindValue("Select IsNull(Max(Cast(Srl as Integer)),'') from Stock where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "'")) + 1
        If Len(TxtSrl.text) < 6 Then TxtSrl.text = PAD(TxtSrl.text, 6, "0")
        
        Dim mStart As String, mEnd As String
        mStart = FindData("DocTypes", "LimitFrom", "Code='" + gType + "' and Branch='" + gBranch + "'")
        mEnd = FindData("DocTypes", "LimitTo", "Code='" + gType + "' and Branch='" + gBranch + "'")
        If Val(mStart) > Val(TxtSrl.text) Then
            TxtSrl.text = mStart
        Else
            TxtSrl.text = FindDocno("Select isnull(max(Cast(srl as Integer)),'') as srl from Stock where yearcode='" + gYearcode + "' and type='" + gType + "'")
        End If
        If FindValue("Select Srl From Stock Where Branch ='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And Srl ='" + TxtSrl.text + "'") <> "" Then TxtSrl.text = TxtSrl.text + 1
        If Len(TxtSrl.text) < 6 Then TxtSrl.text = PAD(TxtSrl.text, 6, "0")
        
        'If gCompany <> "SURAJ" Then
        Dim mVauto As String
        mVauto = FindValue("Select vauto From DocTypes WHere branch = '" + gBranch + "' And Code = '" + gType + "'")
        If UCase(mVauto) = "N" Then
            TxtSrl.text = ""
            With frmdocno
                .mtype = gType
                .mprefix = "        "
                .mtable = "Stock"
                .mDocDate = datedoc.mDocDate
                .Show vbModal
                If .Tag <> "" Then
                    TxtSrl.text = .Tag
                    If Val(TxtSrl.text) < Val(mStart) Then TxtSrl.text = mStart
                End If
            End With
            Unload frmdocno
        End If
        If TxtSrl.text <> "" Then
              gPrefix = "        "
              mprefix = gPrefix
              msrl = TxtSrl.text
        End If
        If TxtSrl.text = "" Then
            Exit Sub
        End If
        
'        rsStock.Open "Select StockSerial,isnull(Sum(Qty),0) as Qty From " + mTempStock + " Where StockSerial<>'' Group By StockSerial", CnnDatabase, adOpenKeyset, adLockReadOnly
'        If rsStock.EOF <> True Then
'            Do While rsStock.EOF <> True
'                Dim mLicQty As String, mLicImpQty As String, mLicOD As String, mQtyImp As String
'                mLicQty = FindValue("Select Sum(Qty) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                mLicOD = FindValue("Select OD From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                mQtyImp = FindValue("Select Sum(QtyImp) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                If mLicQty <> "" Then
'                    If Val(mLicOD) >= 42 Then
'                        mLicImpQty = Round(mLicQty * 135 / 100, 2)
'                    Else
'                        mLicImpQty = Round(mLicQty * 118 / 100, 2)
'                    End If
'                End If
'                If Val(mQtyImp) + Val(rsStock!Qty) > Val(mLicImpQty) Then
'                    MsgBox "Qty not allow more than License Allowed qty Lic No is " + rsStock!StockSerial + "", vbOKOnly + vbCritical
'                   ' CnnDatabase.RollbackTrans
'                    rsStock.Close
'
'                    Exit Sub
'                Else
'                    'CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + " + rsStock!Qty + " Where LicNo ='" + rsStock!StockSerial + "'"
'                End If
'                rsStock.MoveNext
'            Loop
'        End If
'        rsStock.Close
    
        SaveData
    Else
'        rsStock.Open "Select StockSerial,isnull(Sum(Qty),0) as Qty From " + mTempStock + " Where StockSerial<>'' Group By StockSerial", CnnDatabase, adOpenKeyset, adLockReadOnly
'        If rsStock.EOF <> True Then
'            Do While rsStock.EOF <> True
'                'Dim mLicQty As String, mLicImpQty As String, mLicOD As String, mQtyImp As String
'                mLicQty = FindValue("Select Sum(Qty) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                mLicOD = FindValue("Select OD From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                mQtyImp = FindValue("Select Sum(QtyImp) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                If mLicQty <> "" Then
'                    If Val(mLicOD) >= 42 Then
'                        mLicImpQty = Round(mLicQty * 135 / 100, 2)
'                    Else
'                        mLicImpQty = Round(mLicQty * 118 / 100, 2)
'                    End If
'                End If
'                If Val(mQtyImp) + Val(rsStock!Qty) > Val(mLicImpQty) Then
'                    MsgBox "Qty not allow more than License Allowed qty Lic No is " + rsStock!StockSerial + "", vbOKOnly + vbCritical
'                   'CnnDatabase.RollbackTrans
'                    rsStock.Close
'
'                    Exit Sub
'                Else
'                    'CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + " + rsStock!Qty + " Where LicNo ='" + rsStock!StockSerial + "'"
'                End If
'                rsStock.MoveNext
'            Loop
'        End If
'        rsStock.Close
'
        SaveData
    End If
End Sub

Private Sub datechallan_nextsetfocus()
    cmdpickorder.SetFocus
End Sub

Private Sub datedoc_nextsetfocus()
    If cmbparty.Enabled = True Then cmbparty.SetFocus
End Sub
Private Sub docno_cmdaccept()
    docno.Visible = False
    SaveData
End Sub

Private Sub docno_cmddiscard()
    docno.Visible = False
End Sub

Private Sub excise_exciseaccept()
    Excise.Visible = False
    cmbtaxname_click
    billamtcalc
End Sub

Private Sub excise_excisediscard()
    Excise.Visible = False
End Sub

Private Sub Form_Activate()
    datedoc.datesetfocus
End Sub

Private Sub GridCharges_Click()
    mRow = GridCharges.RowSel
    mCol = GridCharges.ColSel
'    If UCase(gBranch) = "0000TV" Then
'        If InStr(1, GridCharges.TextMatrix(mRow, 0), "Net ") <> 0 Then Exit Sub
'    End If
    If mCol <> 4 Then Exit Sub
    GridCharges.Row = mRow
    GridCharges.Col = mCol
    txtValue.Move GridCharges.Left + GridCharges.CellLeft, GridCharges.Top + GridCharges.CellTop, GridCharges.CellWidth, GridCharges.CellHeight
    txtValue.text = GridCharges.TextMatrix(mRow, mCol)
    txtValue.Visible = True
    txtValue.SetFocus
End Sub

Private Sub GridCharges_Scroll()
    txtValue.Visible = False
End Sub


Private Sub TxtAdvLicNo_DblClick()
    Exit Sub
    If cmbparty.text = "" Then
        cmbparty.SetFocus
        MsgBox "Dear User, Please select party name first", vbOKOnly + vbInformation
        Exit Sub
    End If
    mpartycode = FindValue("select code from master where flag='L' and name='" + cmbparty.text + "'")
    If mpartycode <> "" Then
        Dim OD As String
        For i = 0 To gridallocation.Rows - 1
            If gridallocation.TextMatrix(i, 0) = "OD" Then
                OD = gridallocation.TextMatrix(i, 1)
            End If
        Next
        If OD <> "" Then
            If Val(OD) < 42 Then
                frmpickdata.mPickType = "Advance License"
                frmpickdata.mrepstr = " Select '' as Sel, LicNo,QtyImp as ImportedQty From AdvanceLic Where ExpDate>='" + Format(datedoc.mDocDate, "DD-MMM-YYYY") + "' and OD <'41.99'"
                frmpickdata.lblheading.Caption = "Pick From Advance License"
                frmpickdata.mFormOpen = ""
                frmpickdata.Show
            ElseIf Val(OD) >= 42 Then
                frmpickdata.mPickType = "Advance License"
                frmpickdata.mrepstr = " Select '' as Sel,LicNo,QtyImp as ImportedQty From AdvanceLic Where ExpDate>='" + Format(datedoc.mDocDate, "DD-MMM-YYYY") + "' and OD='42'"
                frmpickdata.mFormOpen = ""
                frmpickdata.lblheading.Caption = "Pick From Advance License"
                frmpickdata.Show
            End If
        End If
    End If
End Sub

Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 38 Then
        If mRow > 1 Then
            'gridcharges.TextMatrix(mRow, mCol) = Val(txtValue.Text)
            mRow = mRow - 1
            GridCharges.RowSel = mRow: GridCharges.ColSel = 4
            GridCharges_Click
        End If
    ElseIf KeyCode = 40 Then
        If mRow < GridCharges.Rows - 1 Then
            'gridcharges.TextMatrix(mRow, mCol) = Val(txtValue.Text)
            mRow = mRow + 1
            GridCharges.RowSel = mRow: GridCharges.ColSel = 4
            GridCharges_Click
        End If
    ElseIf KeyCode = 13 Then
        'gridcharges.TextMatrix(mRow, mCol) = Val(txtValue.Text)
        txtValue.Visible = False
    End If
End Sub
Private Sub txtValue_Change()
    GridCharges.TextMatrix(mRow, 4) = Val(txtValue.text)
    GridCharges.TextMatrix(mRow, 5) = Val(txtValue.text)
    billamtcalc
End Sub
Private Sub txtValue_KeyPress(KeyAscii As Integer)
    NumericText KeyAscii, txtValue
End Sub
Public Function NumericText(keyvalue As Integer, keystring As TextBox, Optional mNegAccept As Boolean = False, Optional mDecimal As Boolean = True)
    If keyvalue = 8 Then
       If keystring.text <> "" Then
          If Len(keystring.text) <= 1 Then
             keystring.text = ""
          Else
             keystring.text = Mid(keystring, 1, Len(keystring.text) - 1)
             keystring.SelStart = Len(keystring.text) + 1
          End If
       End If
    End If
    
    If keyvalue >= 48 And keyvalue <= 57 Then
       keyvalue = keyvalue
    Else
       If keyvalue = 46 Then
          keyvalue = keyvalue
       ElseIf keyvalue = 189 Then
          keyvalue = keyvalue
       Else
          keyvalue = 0
       End If
    End If
End Function

Private Sub Form_Load()
    'DATEENTRY - INWARD CHALLAN
    mtype = gType
    mentryflag = "purchasechallan"
    msubtype = gSubtype
    
    If UCase(gEntrymode) = "PRINT" Then
        cmdsave.Caption = "Print"
    End If
    Entrymode = gEntrymode
    If gEntrymode = "Print" Then
        frmpurchase.Caption = gType + "    -  Print Mode"
    ElseIf gEntrymode = "Add" Then
        frmpurchase.Caption = gType + "    -  Add Mode"
    ElseIf gEntrymode = "Edit" Then
        frmpurchase.Caption = gType + "    -  Edit Mode"
    End If
    gYearcode = gYearcode
    mprefix = gPrefix
    msrl = gSrl
    FetchChargesinGrid GridCharges, gType
    txtbillamt.Enabled = False
    txtbillamt.Locked = True
    txtexciseamt.Locked = True
    frmpurchase.Height = 9390
    frmpurchase.Width = 13018
    'Call formsetting(frmpurchase)
    formcenter Me
    Call datedoc.getdate(Date)
    Call datemfg.getdate(Date)
    datedoc.periodcheck = ""
    datechallan.periodcheck = ""
    
    Call comboboxaddfromdata(cmbitemcode, "Select code from itemmaster where flag='L' order by code", "code")
    Call comboboxaddfromdata(cmbitemname, "Select name from itemmaster where flag='L' order by name", "name")
    Call comboboxaddfromdata(cmbtaxcode, "Select code from taxmaster where scope='P' order by code", "code")
    Call comboboxaddfromdata(cmbtaxname, "Select name from taxmaster where scope='P' order by name", "name")
    Call comboboxaddfromdata(cmbgodown, "Select name from stores where branch='" + gBranch + "' order by name", "name")
    Call comboboxaddfromdata(cmbparty, "Select name from master where flag='L' and CanPurchase='1' order by name ", "name")
    
    ''Call comboboxaddfromdata(cmbBuyer, "Select name from master where flag='L' and canpurchase='1' order by name", "name")
    comboboxaddfromdata lblunit1, "Select ShortName From UnitMaster", "ShortName"
    comboboxaddfromdata cmbperunit, "Select ShortName From UnitMaster", "ShortName"
    
    Call txtboxtextblank(frmpurchase)
    
    mTempStock = TempFileCreate("Stock", "")
    Call griddataentryheadingset("DATEENTRY - INWARD CHALLAN", gridprod)
    Call datedoc.getdate(Date)
    Call datemfg.getdate(Date)
    Call datechallan.getdate(Date)
    
          
    mTempItemAddon = TempFileCreate("Addon@D", "")
    
    'Call addon.variabledefine(gYearCode, "IC", mtype, mprefix, msrl)
    'Call prodaddon.variabledefine(gYearCode, "@D", mtype, mprefix, msrl)
    'ExcisePost = Findvalue("Select DftExcPost from Doctypes Where Code = '" + mtype + "' And Branch = '" + gbranch + "'")
    Call Excise.variabledefine(gYearcode, "IC", mtype, mprefix, msrl)
    Excise.getdataexcise
    
    Call addon.GetData("IC", mtype)
    'Call prodaddon.GetData("IC", mtype)
    doctypedefaultvar
    mPickFrom = "ordersstk"
    TxtLastSrl.text = FindValue("select IsNull(max(srl),'') from Purchase where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + mtype + "'")
    
'    mCharge1 = FindValue("Select Head From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V002'")
'    mVal1 = FindValue("Select Fld From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V002'")
'    If mCharge1 <> "" Then
'        LblCharges1.Visible = True
'        LblCharges1.Caption = mCharge1
'        txtCharges1.Visible = True
'        txtCharges1.ToolTipText = mVal1
'    End If
'
'    mCharge2 = FindValue("Select Head From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And fld = 'V003'")
'    mVal2 = FindValue("Select Fld From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V003'")
'    If mCharge2 <> "" Then
'        LblCharges2.Visible = True
'        LblCharges2.Caption = mCharge2
'        txtCharges2.Visible = True
'        txtCharges2.ToolTipText = mVal2
'    End If
'
'    mCharge3 = FindValue("Select Head From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V004'")
'    mval3 = FindValue("Select Fld From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V004'")
'    If mCharge3 <> "" Then
'        LblCharges3.Visible = True
'        LblCharges3.Caption = mCharge3
'        txtCharges3.Visible = True
'        txtCharges3.ToolTipText = mval3
'    End If
'
'    mCharge4 = FindValue("Select Head From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V005'")
'    mVal4 = FindValue("Select Fld From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V005'")
'    If mCharge4 <> "" Then
'        LblCharges4.Visible = True
'        LblCharges4.Caption = mCharge4
'        txtCharges4.Visible = True
'        txtCharges4.ToolTipText = mVal4
'    End If
'
'    mCharge5 = FindValue("Select Head From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V006'")
'    mval5 = FindValue("Select Fld From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V006'")
'    If mCharge5 <> "" Then
'        LblCharges5.Visible = True
'        LblCharges5.Caption = mCharge5
'        txtCharges5.Visible = True
'        txtCharges5.ToolTipText = mval5
'    End If
'
'    mCharge6 = FindValue("Select Head From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V007'")
'    mVal6 = FindValue("Select Fld From Charges Where DocType = '" + mType + "' And Branch = '" + gBranch + "' And Fld = 'V007'")
'    If mCharge6 <> "" Then
'        LblCharges6.Visible = True
'        LblCharges6.Caption = mCharge6
'        txtCharges6.Visible = True
'        txtCharges6.ToolTipText = mVal6
'    End If
    
    
    Load FrmItemAddon
    FrmItemAddon.mtempaddon = mTempItemAddon
    FrmItemAddon.msubtype = gSubtype
    FrmItemAddon.mtype = gType
    
    Load FrmAddon
    FrmAddon.msubtype = gSubtype
    FrmAddon.mtype = gType
    FrmAddon.SetData
    
    ' Add on 27-6-12 for Sum of both Qty
    If lblmfg.Caption = "0" Then lblmfg.Caption = "--Not Calc--"
    If lblmfg2.Caption = "0" Then lblmfg2.Caption = "--Not Calc--"
    
    mTempAlloc = tempfileallocation
    
   If UCase(gEntrymode) <> "ADD" Then GetDataEdit
   If UCase(gEntrymode) = "PRINT" Then
        cmdsave.Enabled = True
        gridprod.Enabled = False
        cmdexcise.Enabled = False
        cmdprodchange.Enabled = False
        cmdproddelete.Enabled = False
        cmdaddon.Enabled = False
        cmdCancel.Enabled = False
        txtaddtax.Enabled = False
        txtaddtax2.Enabled = False
        cmbtaxcode.Enabled = False
        cmbtaxname.Enabled = False
        txtamt.Enabled = False
        'txtamt1.Enabled = False
        txtbillamt.Enabled = False
        txtcess.Enabled = False
'        txtCharges1.Enabled = False
'        txtCharges2.Enabled = False
'        txtCharges3.Enabled = False
'        txtCharges4.Enabled = False
'        txtCharges5.Enabled = False
'        txtCharges6.Enabled = False
        cmdpickorder.Enabled = False
   ElseIf UCase(gEntrymode) = "DELETE" Then
        cmdsave.Caption = "Delete"
        gridprod.Enabled = False
        cmdexcise.Enabled = False
        cmdprodchange.Enabled = False
        cmdproddelete.Enabled = False
   End If
   If cmbexciseper.text = "None" Then cmdexcise.Enabled = False
End Sub

Private Function allocationsetingrid()
    rsAllocation.CursorLocation = adUseClient
    rsAllocation.Open "select allocation from allocated  where code='" + cmbitemcode.text + "' and allocation<>'Quality'", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsAllocation.EOF = False Then
        rsAllocation.MoveFirst
        gridallocation.Rows = 0
        gridallocation.Cols = 2
        Do Until rsAllocation.EOF
            gridallocation.Rows = gridallocation.Rows + 1
            mRow = gridallocation.Rows - 1
            gridallocation.TextMatrix(mRow, 0) = rsAllocation.Fields("allocation")
            rsAllocation.MoveNext
        Loop
        gridallocation.ColWidth(0) = 800
        gridallocation.ColWidth(1) = 1500
        gridallocation.FixedCols = 1
    Else
        gridallocation.Rows = 0
        gridallocation.Cols = 0
    End If
    rsAllocation.Close
End Function

Private Sub gridallocation_Click()
    If gridallocation.ColSel = 0 Then Exit Sub
    mRow = gridallocation.RowSel
    Call comboboxaddfromdata(cmballocation, "select dft from allocations where name='" + gridallocation.TextMatrix(mRow, 0) + "'", "dft")
    With gridallocation
        .Row = mRow
        .Col = 1
        cmballocation.Top = .Top + .CellTop
        cmballocation.Left = .Left + .CellLeft
        cmballocation.Width = .CellWidth - 250
        cmballocation.text = .TextMatrix(mRow, 1)
        cmballocation.Visible = True
    End With
    cmballocation.SetFocus
End Sub

Private Function gridheadingsetting()
    With gridprod
        .Rows = 2
        .Cols = 26
        mRow = 0
        .TextMatrix(mRow, 1) = "Sno."
        .TextMatrix(mRow, 2) = "Product Code"
        .TextMatrix(mRow, 3) = "Product Name"
        .TextMatrix(mRow, 4) = "Store"
        .TextMatrix(mRow, 5) = "Qty."
        .TextMatrix(mRow, 6) = "Rate"
        .TextMatrix(mRow, 7) = "Per"
        .TextMatrix(mRow, 8) = "Value"
        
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

Private Sub Text1_Change()

End Sub



Private Sub printdoc_cancelprint()
      printdoc.Visible = False
End Sub

Private Sub printdoc_printdoc()
    pointerglass
    columntotal(0) = 0
    columntotal(1) = 0
    columntotal(2) = 0
    columntotal(3) = 0
    columntotal(4) = 0
    columntotal(5) = 0
    columntotal(6) = 0
    columntotal(7) = 0
    columntotal(8) = 0
    columntotal(9) = 0
    columntotal(10) = 0
    columntotal(11) = 0
    
    columntotal(12) = 0
    columntotal(13) = 0
    columntotal(14) = 0
    columntotal(15) = 0
    
    Call PrintVoucher(gYearcode, gType, gPrefix, gSrl, printdoc.mdesignname)
    printdoc.Visible = False
    pointerdefault
End Sub

Private Sub txtaddtax_LostFocus()
    billamtcalc
End Sub

Private Sub txtaddtax2_LostFocus()
    billamtcalc
End Sub

Private Sub txtbatch_Change()
    prodamtcalc
End Sub

Private Sub txtbatch_LostFocus()
    prodamtcalc
End Sub

'Private Sub txtCharges1_LostFocus()
'        Dim rsCharges1 As New ADODB.Recordset
'        rsCharges1.Open "Select * from Charges Where Branch = '" + gBranch + "' And Head = '" + LblCharges1.Caption + "'", CnnDatabase, adOpenStatic, adLockReadOnly
'        If rsCharges1.EOF <> True Then
'            If rsCharges1!Head = LblCharges1.Caption Then
'                If rsCharges1!EQAmt = "+" Then
'                    txtCharges1.text = Val(txtCharges1.text)
'                    mEqAmtAdd1 = Val(txtCharges1.text)
'                ElseIf rsCharges1!EQAmt = "-" Then
'                    'txttaxable.Text = Val(txttaxable.Text) - Val(txtCharges1.Text)
'                    txtCharges1.text = Val(txtCharges1.text)
'                    mEQAmtLess1 = Val(txtCharges1.text * -1)
'                End If
'                If rsCharges1!EQTax = "+" Then
'                    txtCharges1.text = Val(txtCharges1.text)
'                    mEQTaxAdd1 = Val(txtCharges1.text)
'                ElseIf rsCharges1!EQTax = "-" Then
'                    'txttaxable.Text = Val(txttaxable.Text) - Val(txtCharges1.Text)
'                    txtCharges1.text = Val(txtCharges1.text)
'                    mEQTaxLess1 = Val(txtCharges1.text * -1)
'                End If
'                If rsCharges1!EQExc = "+" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges1.text = Val(txtCharges1.text)
'                        mEQExcAdd1 = Val(txtCharges1.text)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                ElseIf rsCharges1!EQExc = "-" Then
'                    If cmbexciseper.text <> "None" Then
'                        'txttaxable.Text = Val(txttaxable.Text) - Val(txtCharges1.Text)
'                        txtCharges1.text = Val(txtCharges1.text)
'                        mEQExcLess1 = Val(txtCharges1.text * -1)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                End If
'            End If
'
'        End If
'        rsCharges1.Close
'
'        billamtcalc
'        cmbtaxname_click
'End Sub
'
'
'Private Sub txtCharges2_LostFocus()
'   Dim rsCharges2 As New ADODB.Recordset
'
'        rsCharges2.Open "Select * from Charges Where Branch = '" + gBranch + "' And Head = '" + LblCharges2.Caption + "'", CnnDatabase, adOpenStatic, adLockReadOnly
'        If rsCharges2.EOF <> True Then
'            If rsCharges2!Head = LblCharges2.Caption Then
'                If rsCharges2!EQAmt = "+" Then
'                    txtCharges2.text = Val(txtCharges2.text)
'                    mEqAmtAdd2 = Val(txtCharges2.text)
'                ElseIf rsCharges2!EQAmt = "-" Then
'                    txtCharges2.text = Val(txtCharges2.text)
'                    mEQAmtLess2 = Val(txtCharges2.text * -1)
'                End If
'                If rsCharges2!EQTax = "+" Then
'                    txtCharges2.text = Val(txtCharges2.text)
'                    mEQTaxAdd2 = Val(txtCharges2.text)
'                ElseIf rsCharges2!EQTax = "-" Then
'                    txtCharges2.text = Val(txtCharges2.text)
'                    mEQTaxLess2 = Val(txtCharges2.text * -1)
'                End If
'                If rsCharges2!EQExc = "+" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges2.text = Val(txtCharges2.text)
'                        mEQExcAdd2 = Val(txtCharges2.text)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                ElseIf rsCharges2!EQExc = "-" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges2.text = Val(txtCharges2.text)
'                        mEQExcLess2 = Val(txtCharges2.text * -1)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                End If
'            End If
'
'        End If
'        rsCharges2.Close
'        cmbtaxname_click
'        billamtcalc
'End Sub
'
'Private Sub txtCharges3_LostFocus()
'        Dim rsCharges3 As New ADODB.Recordset
'
'        rsCharges3.Open "Select * from Charges Where Branch = '" + gBranch + "' And Head = '" + LblCharges3.Caption + "'", CnnDatabase, adOpenStatic, adLockReadOnly
'        If rsCharges3.EOF <> True Then
'            If rsCharges3!Head = LblCharges3.Caption Then
'                If rsCharges3!EQAmt = "+" Then
'                    txtCharges3.text = Val(txtCharges3.text)
'                    mEqAmtAdd3 = Val(txtCharges3.text)
'                ElseIf rsCharges3!EQAmt = "-" Then
'                    txtCharges3.text = Val(txtCharges3.text)
'                    mEQAmtLess3 = Val(txtCharges3.text * -1)
'                End If
'                If rsCharges3!EQTax = "+" Then
'                    txtCharges3.text = Val(txtCharges3.text)
'                    mEQTaxAdd3 = Val(txtCharges3.text)
'                ElseIf rsCharges3!EQTax = "-" Then
'                    txtCharges3.text = Val(txtCharges3.text)
'                    mEQTaxLess3 = Val(txtCharges3.text * -1)
'                End If
'                If rsCharges3!EQExc = "+" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges3.text = Val(txtCharges3.text)
'                        mEQExcAdd3 = Val(txtCharges3.text)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                ElseIf rsCharges3!EQExc = "-" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges3.text = Val(txtCharges3.text)
'                        mEQExcLess3 = Val(txtCharges3.text * -1)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                End If
'            End If
'
'        End If
'        rsCharges3.Close
'        cmbtaxname_click
'        billamtcalc
'End Sub
'
'Private Sub txtCharges4_LostFocus()
' Dim rsCharges4 As New ADODB.Recordset
'
'        rsCharges4.Open "Select * from Charges Where Branch = '" + gBranch + "' And Head = '" + LblCharges4.Caption + "'", CnnDatabase, adOpenStatic, adLockReadOnly
'        If rsCharges4.EOF <> True Then
'            If rsCharges4!Head = LblCharges4.Caption Then
'                If rsCharges4!EQAmt = "+" Then
'                    txtCharges4.text = Val(txtCharges4.text)
'                    mEqAmtAdd4 = Val(txtCharges4.text)
'                ElseIf rsCharges4!EQAmt = "-" Then
'                    txtCharges4.text = Val(txtCharges4.text)
'                    mEQAmtLess4 = Val(txtCharges4.text * -1)
'                End If
'                If rsCharges4!EQTax = "+" Then
'                    txtCharges4.text = Val(txtCharges4.text)
'                    mEQTaxAdd4 = Val(txtCharges4.text)
'                ElseIf rsCharges4!EQTax = "-" Then
'                    txtCharges4.text = Val(txtCharges4.text)
'                    mEQTaxLess4 = Val(txtCharges4.text * -1)
'                End If
'                If rsCharges4!EQExc = "+" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges4.text = Val(txtCharges4.text)
'                        mEQExcAdd4 = Val(txtCharges4.text)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                ElseIf rsCharges4!EQExc = "-" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges4.text = Val(txtCharges4.text)
'                        mEQExcLess4 = Val(txtCharges4.text * -1)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                End If
'            End If
'
'        End If
'        rsCharges4.Close
'        cmbtaxname_click
'        billamtcalc
'End Sub
'Private Sub txtCharges5_LostFocus()
' Dim rsCharges5 As New ADODB.Recordset
'
'        rsCharges5.Open "Select * from Charges Where Branch = '" + gBranch + "' And Head = '" + LblCharges5.Caption + "'", CnnDatabase, adOpenStatic, adLockReadOnly
'        If rsCharges5.EOF <> True Then
'            If rsCharges5!Head = LblCharges5.Caption Then
'                If rsCharges5!EQAmt = "+" Then
'                    txtCharges5.text = Val(txtCharges5.text)
'                    mEqAmtAdd5 = Val(txtCharges5.text)
'                ElseIf rsCharges5!EQAmt = "-" Then
'                    txtCharges5.text = Val(txtCharges5.text)
'                    mEQAmtLess5 = Val(txtCharges5.text * -1)
'                End If
'                If rsCharges5!EQTax = "+" Then
'                    txtCharges5.text = Val(txtCharges5.text)
'                    mEQTaxAdd5 = Val(txtCharges5.text)
'                ElseIf rsCharges5!EQTax = "-" Then
'                    txtCharges5.text = Val(txtCharges5.text)
'                    mEQTaxLess5 = Val(txtCharges5.text * -1)
'                End If
'                If rsCharges5!EQExc = "+" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges5.text = Val(txtCharges5.text)
'                        mEQExcAdd5 = Val(txtCharges5.text)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                ElseIf rsCharges5!EQExc = "-" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges5.text = Val(txtCharges5.text)
'                        mEQExcLess5 = Val(txtCharges5.text * -1)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                End If
'            End If
'
'        End If
'        rsCharges5.Close
'        cmbtaxname_click
'        billamtcalc
'End Sub
'Private Sub txtCharges6_LostFocus()
' Dim rsCharges6 As New ADODB.Recordset
'
'        rsCharges6.Open "Select * from Charges Where Branch = '" + gBranch + "' And Head = '" + LblCharges6.Caption + "'", CnnDatabase, adOpenStatic, adLockReadOnly
'        If rsCharges6.EOF <> True Then
'            If rsCharges6!Head = LblCharges6.Caption Then
'                If rsCharges6!EQAmt = "+" Then
'                    txtCharges6.text = Val(txtCharges6.text)
'                    mEqAmtAdd6 = Val(txtCharges6.text)
'                ElseIf rsCharges6!EQAmt = "-" Then
'                    txtCharges6.text = Val(txtCharges6.text)
'                    mEQAmtLess6 = Val(txtCharges6.text * -1)
'                End If
'                If rsCharges6!EQTax = "+" Then
'                    txtCharges6.text = Val(txtCharges6.text)
'                    mEQTaxAdd6 = Val(txtCharges6.text)
'                ElseIf rsCharges6!EQTax = "-" Then
'                    txtCharges6.text = Val(txtCharges6.text)
'                    mEQTaxLess6 = Val(txtCharges6.text * -1)
'                End If
'                If rsCharges6!EQExc = "+" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges6.text = Val(txtCharges6.text)
'                        mEQExcAdd6 = Val(txtCharges6.text)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                ElseIf rsCharges6!EQExc = "-" Then
'                    If cmbexciseper.text <> "None" Then
'                        txtCharges6.text = Val(txtCharges6.text)
'                        mEQExcLess6 = Val(txtCharges6.text * -1)
'                    Else
'                        txtexciseamt.text = 0
'                    End If
'                End If
'            End If
'
'        End If
'        rsCharges6.Close
'        cmbtaxname_click
'        billamtcalc
'End Sub

Private Sub txtlastsrl_Change()
    TxtLastSrl.text = ""
End Sub

Private Sub txtnarr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdaddon.SetFocus
End Sub

Private Function GetDataEdit()
    rsPurch.CursorLocation = adUseClient
    rsPurch.Open "Select * from purchase where Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsPurch.EOF = False Then
        gYearcode = rsPurch!YearCode
        gSrl = rsPurch!Srl
        rsStock.CursorLocation = adUseClient
        rsStock.Open "insert into " + mTempStock + " Select * from stock where Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "' ", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        Call datedoc.getdate(rsPurch.Fields("docdate"))
        txtchlnnumber.text = rsPurch.Fields("billnumber")
        Call datechallan.getdate(rsPurch.Fields("billdate"))
       ' txtamt1.text = rsPurch.Fields("amt1")
        txtamt.text = rsPurch.Fields("amt")
'        txtCharges1.text = Abs(rsPurch.Fields("Val2"))
'        txtCharges2.text = Abs(rsPurch.Fields("Val3"))
'        txtCharges3.text = Abs(rsPurch.Fields("Val4"))
'        txtCharges4.text = Abs(rsPurch.Fields("Val5"))
'        txtCharges5.text = Abs(rsPurch.Fields("Val6"))
'        txtCharges6.text = Abs(rsPurch.Fields("Val7"))

            For i = 1 To GridCharges.Rows - 1
                GridCharges.TextMatrix(i, 4) = rsPurch.Fields("Amt" + CStr(Val(Right(GridCharges.TextMatrix(i, 0), 3))))
                GridCharges.TextMatrix(i, 5) = rsPurch.Fields("Amt" + CStr(Val(Right(GridCharges.TextMatrix(i, 0), 3))))
            Next

        LblCurrName.Caption = rsPurch.Fields("Currname")
        LBLCURRATE.text = rsPurch.Fields("Currrate")
                    
                    
        cmbparty.text = FindValue("select name from master where code='" + rsPurch.Fields("code") + "' and flag='L'")
        ComboDataSelect cmbtaxname, FindValue("select name from taxmaster where scope='P' and code='" + rsPurch.Fields("taxcode") + "'")
        mpartycode = rsPurch.Fields("code")
        TxtSrl.text = rsPurch.Fields("srl")
        txtcrperiod.text = rsPurch.Fields("CrPeriod")
        
        Dim ExcAs As String
        ExcAs = FindValue("select Exciseas from stockexcise where Branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'")
        If ExcAs = "2" Then
            cmbexciseper.text = "Entry"
        Else
            cmbexciseper.text = "None"
        End If
        
        cmbtaxname_click
        billamtcalc
        msqlstr = " from " + mTempStock + " as a"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=a.code"
        msqlstr = msqlstr + " inner join stores on stores.code=a.store and Stores.branch=a.branch"
        msqlstr = msqlstr + " order by a.sno"
        Call griddataentrysetting("DATEENTRY - INWARD CHALLAN", msqlstr, gridprod)
        Excise.GetEditData rsPurch!YearCode, rsPurch!Type, rsPurch!Prefix, rsPurch!Srl
        
        CnnDatabase.Execute "Insert into " + mTempItemAddon + "   Select * From Addon@d Where Branch='" + gBranch + "' And  YearCode='" + gYearcode + "' And Type='" + gType + "' And Prefix='" + gPrefix + "' And Srl='" + gSrl + "' "
        
        CnnDatabase.Execute "Delete from " + mTempItemAddon + " Where Sno not in (Select Sno From " + mTempStock + ") "
        
        cmbparty.Enabled = False
        cmbexciseper.Enabled = False
        
        lblmfg.Caption = FindValue("select isnull(sum(qty),0) as qty from " + mTempStock)
        lblmfg2.Caption = FindValue("select isnull(sum(qty2),0) as qty2 from " + mTempStock)
    End If
    rsPurch.Close
    gridprod.Rows = gridprod.Rows + 1
    gridprod.FixedRows = 1
    FrmAddon.GetDataEdit
    
    rsPurch.CursorLocation = adUseClient
    rsPurch.Open "Select * from " + mTempStock + " where Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "' ", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsPurch.EOF <> True Then
        Do While rsPurch.EOF <> True
            Dim mChlnnumber As String
            mChlnnumber = rsPurch!YearCode + rsPurch!Type + rsPurch!Prefix + rsPurch!sno + rsPurch!Srl
            If Round(Val(rsPurch!Qty), 2) <> Round(Val(rsPurch!Pending), 2) Then
                MsgBox "Dear , " + gUser + ",Challan Already Adjusted change to view mode ", vbOKOnly + vbInformation
                gEntrymode = "PRINT"
                rsPurch.Close
                Exit Function
            Else
            End If
            rsPurch.MoveNext
        Loop
    End If
    rsPurch.Close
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
    'Call numtxt(KeyAscii, txtamt1)
End Sub

Private Sub txtamt1_LostFocus()
    cmbtaxname_click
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
    'txtQty.SelLength = Len(txtQty)
End Sub

Private Sub txtqty_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If txtqty1.Visible = True Then
            txtqty1.SetFocus
        Else
            txtactqty.SetFocus
        End If
    End If
    Call numtxt(KeyAscii, txtQty)
End Sub

Private Sub txtqty_LostFocus()
    '''jjj
    'If Val(txtqty1.Text) = 0 Then Call UnitConvertion(txtfactor, lbloperator, txtqty, txtqty1, 0, lblunit.Caption, lblunit1.Caption)
    If Val(txtQty.text) = 0 Then txtqty1.GetData 0
        
    If Val(txtqty1.text) = 0 Then
         Call UnitConvertion(cmbitemcode, mtype, mprefix, msrl, mSno, txtQty, txtqty1, lblunit.Caption, lblunit1.text, mTempAlloc, True)
    End If
    txtactqty.GetData Val(txtQty.text)
    txtactqty1.GetData Val(txtqty1.text)
    prodamtcalc
End Sub

Private Sub txtqty1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtactqty.SetFocus
    Call numtxt(KeyAscii, txtqty1)
End Sub

Private Sub txtqty1_LostFocus()
    '''jjjIf Val(txtqty1.Text) <> 0 Then
    'If Val(txtqty.Text) = 0 Then Call unitconversion(txtfactor, lbloperator, txtqty, txtqty1, 1, lblunit.Caption, lblunit1.Caption)
    
      If Val(txtQty.text) = 0 Then
         Call UnitConvertion(cmbitemcode, mtype, mprefix, msrl, mSno, txtQty, txtqty1, lblunit.Caption, lblunit1.text, mTempAlloc, True)
         
         'txtQty.text = UnitConvertion(cmbitemcode, mtype, mprefix, msrl, mSno, txtQty, txtqty1, lblunit.Caption, lblunit1.Caption, mTempAlloc, True)
    End If
    txtactqty.GetData Val(txtQty.text)
    txtactqty1.GetData Val(txtqty1.text)
    prodamtcalc
End Sub

Private Sub txtrate_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtrateper.SetFocus
    Call numtxt(KeyAscii, txtrate)
End Sub

Private Function prodamtcalc()
    If Val(txtrate.text) <> 0 And Val(txtrateper.text) <> 0 Then
           'If chkrateon.Value = 1 Then
            If UCase(lblunit.Caption) <> UCase(cmbperunit.text) Then
                 txtamt.text = Round((Val(txtqty1.text) * Val(txtrate.text)), 2)
            Else
                 txtamt.text = Round(((Val(txtQty.text) / Val(txtrateper.text)) * Val(txtrate.text)), 2)
            End If
    End If
    
    txtdiscnet.text = Val(txtdiscamt.text) + (IIf(Val(txtdisc.text) <> 0, Round(Val(txtdisc.text) * Val(txtamt.text) / 100, 2), 0))
    txtprodamt.text = Val(txtamt.text) - Val(txtdiscnet.text)
    billamtcalc
End Function

Private Function sptotamtcalc()
    GridCharges.TextMatrix(1, 4) = FindValue("select isnull(sum(amt),0) as amt from " + mTempStock)
    GridCharges.TextMatrix(1, 5) = FindValue("select isnull(sum(amt),0) as amt from " + mTempStock)
    cmbtaxname_click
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

Public Function PickData()
    Dim mlinkdocno As String, mOType As String, mOYearCode As String, mOPrefix As String, mOSrl As String
    mlinkdocno = frmpickdata.mlinkdocno
    If mlinkdocno = "" Then Exit Function
    Dim rspick As New ADODB.Recordset
    rspick.CursorLocation = adUseClient
    If mPickFrom = "ordersstk" Then
        rspick.Open "Select * from Ordersstk where (yearcode+type+prefix+srl+sno in(" + mlinkdocno + ")) and Branch='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    End If
    Dim mExcise As String
    
    mExcise = CStr(FindValue("Select isnull(Srl,'') From Stockexcise where branch ='" + gBranch + "' And yearcode+type+prefix+srl+sno in(" + mlinkdocno + ")"))
    If rspick.EOF = False Then
        rspick.MoveFirst
        Do Until rspick.EOF
        If FindValue("Select OrdNumber From " + mTempStock + " Where OrdNumber = '" + rspick.Fields("yearcode") + rspick.Fields("type") + rspick.Fields("prefix") + rspick.Fields("sno") + rspick.Fields("srl") + "'") <> "" Then
             rspick.MoveNext
        Else
            mSno = FindValue("Select Isnull(max(Sno),'') From " + mTempStock + "")
            'If mSno = "" Then mSno = "00001"
            mSno = FindSno(mSno)
            'cnnDataBase.Execute "Delete From " + mTempItemAddon
            rsStock.CursorLocation = adUseClient
            rsStock.Open "select * from " + mTempStock + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
                With rsStock
                    .AddNew
                    NullValueChange rsStock
                    .Fields("ordnumber") = rspick.Fields("yearcode") + rspick.Fields("type") + rspick.Fields("prefix") + rspick.Fields("sno") + rspick.Fields("srl")
                    .Fields("yearcode") = gYearcode
                    .Fields("maintype") = "PR"
                    .Fields("subtype") = "IC"
                    .Fields("type") = mtype
                    .Fields("prefix") = mprefix
                    .Fields("srl") = msrl
                    .Fields("branch") = gBranch
                    .Fields("sno") = mSno
                    .Fields("code") = rspick.Fields("code")
                    .Fields("currname") = rspick.Fields("CurrName")
                    .Fields("currrate") = rspick.Fields("CurrRate")
                    .Fields("docdate") = datedoc.mDocDate
                    .Fields("unit") = rspick.Fields("unit")
                    '.Fields("perunit") = rspick.Fields("perunit")
                    chkrateon.Value = IIf(rspick.Fields("rateon") = 1, 1, 0)
                    .Fields("perunit") = rspick.Fields("PerUnit")
                    .Fields("qty") = Round(rspick.Fields("pending"), 2)
                    Dim Altunit As String
                    Altunit = ""
                    Altunit = FindValue("Select isnull(SecondUnit,0) From ItemMaster where Code='" + rspick!Code + "'")
                    If Altunit = True Then
                        .Fields("qty2") = rspick.Fields("Qty2")
                    Else
                        .Fields("qty2") = 0
                    End If
                    
                    .Fields("rate") = rspick.Fields("rate")
                    .Fields("disc") = rspick.Fields("disc")
                    .Fields("discamt") = rspick.Fields("discamt")
                    '.Fields("amt") = rspick.Fields("pending") * rspick.Fields("rate")
                    If chkrateon.Value = 1 Then
                        '.Fields("amt") = Round(Val(rspick.Fields("Qty2")) * Val(rspick.Fields("Rate")), 2)
                        If Altunit = True Then
                            .Fields("amt") = Val(rspick.Fields("Qty2")) * Val(rspick.Fields("Rate")) / .Fields("currrate")
                        Else
                            .Fields("amt") = 0
                        End If
                    Else
                        ' txtamt.Text = Round((Val(txtqty.Text) / Val(txtrateper.Text)) * Val(txtrate.Text), 2)
                        .Fields("amt") = Val(rspick.Fields("Pending")) * Val(rspick.Fields("Rate")) / .Fields("currrate")
                    End If
                    .Fields("notinstock") = 0
                    If FindValue("Select IsNull(Code,'') From ItemMaster where Code='" + rspick!Code + "'") <> "" Then
                        .Fields("QCRequire") = FindValue("Select IsNull(QaReqd,'') From ItemMaster where Code='" + rspick!Code + "'")
                        .Fields("mfgdate") = datedoc.mDocDate
                        .Fields("mrp") = 0
                    End If
                    .Fields("store") = rspick.Fields("store")
                    .Fields("narr") = rspick.Fields("narr")
                    .Fields("branch") = gBranch
                    .Fields("zqty") = Trim(Str(Val(rspick.Fields("pending"))))
                    .Fields("chlnnumber") = ""
                    .Fields("rateper") = rspick.Fields("rateper")
                    .Fields("expdate") = datedoc.mDocDate
                    .Fields("chlndate") = datedoc.mDocDate
                    .Fields("orddate") = rspick.Fields("docdate")
                    .Fields("exciseas") = IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0))
                    .Fields("taxable") = rspick.Fields("pending") * rspick.Fields("rate")
                    .Fields("acceptedqty") = rspick.Fields("pending")
                    .Fields("pending") = rspick.Fields("pending")
                    .Fields("unit2") = rspick.Fields("unit2")
                    .Fields("invoiceqty") = rspick.Fields("pending")
                    .Fields("authorise") = "A01"
                    .Fields("authids") = gUser
                    .Fields("prodate") = datedoc.mDocDate
                    .Fields("HWSerial") = gHWSerial
                    .Fields("HWSerial2") = gHWSerial2
                    .Fields("cancelled") = 0
                    .Fields("firstsno") = 0
                    .Fields("CRate") = rspick.Fields("CRate")
                    .Fields("Rateon") = rspick.Fields("Rateon")
                    .Fields("UnitRate") = rspick.Fields("UnitRate")
                    
                    LblCurrName.Caption = rspick.Fields("Currname")
                    LBLCURRATE.text = rspick.Fields("Currrate")
                    If FindValue("Select Isnull(NonStock,0) From DocTypes where COde='" + mtype + "' And branch ='" + gBranch + "'") = True Then
                        .Fields("NotinStock") = 1
                    End If
                    
                    
                    If mExcise <> "" Then
                        cmbexciseper.text = "Entry"
                    Else
                        cmbexciseper.text = "None"
                    End If
                    
                    
                    cmbexciseper.Enabled = False
                    
                    rsAllocation.CursorLocation = adUseClient
                    rsAllocation.Open "select name from allocations group by name", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
                    If rsAllocation.EOF = False Then
                        rsAllocation.MoveFirst
                        Do Until rsAllocation.EOF
                            For i = 0 To gridallocation.Rows - 1
                                .Fields("X" + rsAllocation.Fields("name")) = rspick.Fields("X" + rsAllocation.Fields("name"))
                            Next
                            rsAllocation.MoveNext
                        Loop
                    End If
                    rsAllocation.Close
                    .Update
                    .Close
                    CnnDatabase.Execute "Insert into " + mTempItemAddon + " Select * from Addon@D where Branch='" + gBranch + "' And YearCode='" + rspick!YearCode + "' And Type='" + rspick!Type + "' And Prefix='" + rspick!Prefix + "' And Srl='" + rspick!Srl + "' And Sno='" + rspick!sno + "'"
                    CnnDatabase.Execute "Update " + mTempItemAddon + " Set Sno='" + mSno + "' where Branch='" + gBranch + "' And YearCode='" + rspick!YearCode + "' And Type='" + rspick!Type + "' And Prefix='" + rspick!Prefix + "' And Srl='" + rspick!Srl + "' And Sno='" + rspick!sno + "'"
                    
                    mOType = rspick.Fields("Type")
                    mOPrefix = rspick.Fields("Prefix")
                    mOSrl = rspick.Fields("Srl")
                    mOYearCode = rspick.Fields("YearCode")
                    'Call prodaddon.blankrecordadd("@D", "PR", "IC", mtype, mprefix, msrl, mSno, rspick.Fields("code"))
                    'mSno = FindSno(mSno)
                End With
                rspick.MoveNext
            End If
        Loop
    End If
    
    rspick.Close
  
  FrmAddon.mOrd = mOYearCode + mOType + mOPrefix + mOSrl
  FrmAddon.PickData
  Dim mOTaxCode As String, mOTaxName As String
  mOTaxCode = FindValue("Select isnull(Taxcode,'') From Orders Where Branch = '" + gBranch + "' And  YearCode = '" + mOYearCode + "' And Type='" + mOType + "' And Prefix = '" + mOPrefix + "'  And Srl='" + mOSrl + "'")
  mOTaxName = FindValue("Select isnull(Name,'') From TaxMaster Where Code = '" + mOTaxCode + "' And Scope ='P'")
 
  ComboDataSelect cmbtaxcode, mOTaxCode
  ComboDataSelect cmbtaxname, mOTaxName
                
    sptotamtcalc
    cmbtaxname_click
    billamtcalc
  
    'txttax.Text = Findvalue("Select isnull(Taxamt,0) From Orders Where Branch = '" + gbranch + "' And  YearCode = '" + mOYearCode + "' And Type='" + mOType + "' And Prefix = '" + mOPrefix + "'  And Srl='" + mOSrl + "'")
    'txtaddtax.Text = Findvalue("Select isnull(addtax,0) From Orders Where Branch = '" + gbranch + "' And  YearCode = '" + mOYearCode + "' And Type='" + mOType + "' And Prefix = '" + mOPrefix + "'  And Srl='" + mOSrl + "'")
    'txtaddtax2.Text = Findvalue("Select isnull(addtax2,0) From Orders Where Branch = '" + gbranch + "' And  YearCode = '" + mOYearCode + "' And Type='" + mOType + "' And Prefix = '" + mOPrefix + "'  And Srl='" + mOSrl + "'")
    'txtbillamt.Text = Findvalue("Select isnull(Amt,0) From Orders Where Branch = '" + gbranch + "' And  YearCode = '" + mOYearCode + "' And Type='" + mOType + "' And Prefix = '" + mOPrefix + "'  And Srl='" + mOSrl + "'")
    msqlstr = " from " + mTempStock + " as a"
    msqlstr = msqlstr + " Inner join itemmaster on itemmaster.code=a.code"
    msqlstr = msqlstr + " Left outer join stores on stores.code=a.store and stores.branch=a.branch"
    msqlstr = msqlstr + " order by a.sno"
    Call griddataentrysetting("DATEENTRY - INWARD CHALLAN", msqlstr, gridprod)
    
    '........................
    lblmfg.Caption = FindValue("select isnull(sum(qty),0) as qty from " + mTempStock)
    lblmfg2.Caption = FindValue("select isnull(sum(qty2),0) as qty2 from " + mTempStock)
    
    
End Function

Private Function pendingordcalc()
    If txtordnumber.text = "" Then Exit Function
    If UCase(gEntrymode) = "ADD" Then txtordqty.text = FindValue("select Round(isnull(sum(pending),0),2) as qty from ordersstk where yearcode='" + Left(txtordnumber.text, 11) + "' And Type='" + Mid(txtordnumber.text, 12, 3) + "' And Prefix='" + Mid(txtordnumber.text, 15, 8) + "' And Sno='" + Mid(txtordnumber.text, 23, 5) + "' And Srl='" + Mid(txtordnumber.text, 28) + "'")
    txtpendingqty.text = Round(Val(txtordqty.text) - Val(FindValue("select isnull(sum(qty),0) as qty from " + mTempStock + " where ordnumber='" + txtordnumber.text + "'")), 2)
End Function

Private Function billamtcalc()
'    If Val(mAss) = 0 Then
On Error Resume Next
    Call Excise.getassesableamt(Val(GridCharges.TextMatrix(1, 5)))
    mAss = Val(GridCharges.TextMatrix(1, 5))
    
    
 '   End If
    'If Val(mEQExcAdd1) <> 0 Or Val(mEQExcAdd2) <> 0 Or Val(mEQExcAdd3) <> 0 Or Val(mEQExcAdd4) <> 0 Then
    '    txtexciseamt.Text = excise.mexciseamt + Val(mEQExcAdd1) + Val(mEQExcAdd2) + Val(mEQExcAdd3) + Val(mEQExcAdd4)
    'Else
    '    txtexciseamt.Text = excise.mexciseamt
    'End If
    'If Val(mEQExcLess1) <> 0 Or Val(mEQExcLess2) <> 0 Or Val(mEQExcLess3) <> 0 Or Val(mEQExcLess4) <> 0 Then
    If cmbexciseper.text <> "None" Then
        txtexciseamt.text = Excise.mexciseamt + Val(mEQExcAdd1) + Val(mEQExcAdd2) + Val(mEQExcAdd3) + Val(mEQExcAdd4) + Val(mEQExcAdd5) + Val(mEQExcAdd6) + Val(mEQExcAdd1) + Val(mEQExcAdd2) + Val(mEQExcAdd3) + Val(mEQExcAdd4) + Val(mEQExcAdd5) + Val(mEQExcAdd6)
    Else
        txtexciseamt.text = 0
    End If
    
    
    
    mBasic = 0: mTaxable = 0
    With GridCharges
        For i = 1 To .Rows - 1
            If .TextMatrix(i, 2) = "+" Then
                mBasic = mBasic + Val(.TextMatrix(i, 5))
            ElseIf .TextMatrix(i, 2) = "-" Then
                mBasic = mBasic - Val(.TextMatrix(i, 5))
            End If
            
            If .TextMatrix(i, 3) = "+" Then
                mTaxable = mTaxable + Val(.TextMatrix(i, 5))
            ElseIf .TextMatrix(i, 3) = "-" Then
                mTaxable = mTaxable - Val(.TextMatrix(i, 5))
            End If
        Next
    End With
    
    txttaxable.text = mTaxable
    txtbillamt.text = mBasic + Val(txttax.text) + Val(txtsurcharge.text) + Val(txtcess.text) + Val(txtaddtax.text) + Val(txtaddtax2.text)
    txtbillamt.text = Round(txtbillamt.text, 2)
    
    
    
    'Else
    '    txtexciseamt.Text = excise.mexciseamt
    'End If
    'If Val(mEQTaxAdd1) <> 0 Or Val(mEQTaxAdd2) <> 0 Or Val(mEQTaxAdd3) <> 0 Or Val(mEQTaxAdd4) <> 0 Then
    '    txttaxable.Text = Val(txtamt1.Text) + Val(txtexciseamt.Text) + Val(mEQTaxAdd1) + Val(mEQTaxAdd2) + Val(mEQTaxAdd3) + Val(mEQTaxAdd4)
    'Else
    '    txttaxable.Text = Val(txtamt1.Text) + Val(txtexciseamt.Text)
    'End If
    'If Val(mEQTaxLess1) <> 0 Or Val(mEQTaxLess2) <> 0 Or Val(mEQTaxLess3) <> 0 Or Val(mEQTaxLess4) <> 0 Then
    'txttaxable.text = Val(txtamt1.text) + Val(txtexciseamt.text) + Val(mEQTaxLess1) + Val(mEQTaxLess2) + Val(mEQTaxLess3) + Val(mEQTaxLess4) + Val(mEQTaxLess5) + Val(mEQTaxLess6) + Val(mEQTaxAdd1) + Val(mEQTaxAdd2) + Val(mEQTaxAdd3) + Val(mEQTaxAdd4) + Val(mEQTaxAdd5) + Val(mEQTaxAdd6)
    'Else
     '   txttaxable.Text = Val(txtamt1.Text) + Val(txtexciseamt.Text)
    'End If
    
    'If Val(mEqAmtAdd1) <> 0 Or Val(mEqAmtAdd2) <> 0 Or Val(mEqAmtAdd3) <> 0 Or Val(mEqAmtAdd4) <> 0 Then
    '    txtbillamt.Text = Val(txtamt1.Text) + Val(txttax.Text) + Val(txtsurcharge.Text) + Val(txtaddtax.Text) + Val(txtexciseamt.Text) + Val(mEqAmtAdd1) + Val(mEqAmtAdd2) + Val(mEqAmtAdd3) + Val(mEqAmtAdd4)
    'Else
    '    txtbillamt.Text = Val(txtamt1.Text) + Val(txttax.Text) + Val(txtsurcharge.Text) + Val(txtaddtax.Text) + Val(txtexciseamt.Text) + Val(mEqAmtAdd1) + Val(mEqAmtAdd2) + Val(mEqAmtAdd3) + Val(mEqAmtAdd4)
    'End If
    'If Val(mEQAmtLess1) <> 0 Or Val(mEQAmtLess2) <> 0 Or Val(mEQAmtLess3) <> 0 Or Val(mEQAmtLess4) <> 0 Then
     'txtbillamt.text = Val(txtamt1.text) + Val(txttax.text) + Val(txtsurcharge.text) + Val(txtaddtax.text) + Val(txtexciseamt.text) + Val(mEQAmtLess1) + Val(mEQAmtLess2) + Val(mEQAmtLess3) + Val(mEQAmtLess4) + Val(mEQAmtLess5) + Val(mEQAmtLess6) + Val(mEqAmtAdd1) + Val(mEqAmtAdd2) + Val(mEqAmtAdd3) + Val(mEqAmtAdd4) + Val(mEqAmtAdd5) + Val(mEqAmtAdd6)
    'Else
    '    txtbillamt.Text = Val(txtamt1.Text) + Val(txttax.Text) + Val(txtsurcharge.Text) + Val(txtaddtax.Text) + Val(txtexciseamt.Text) + Val(mEQAmtLess1) + Val(mEQAmtLess2) + Val(mEQAmtLess3) + Val(mEQAmtLess4)
    'End If
End Function

Private Function batchcount()
    txtbatch.text = FindValue("select isnull(max(batch),'') as batch from " + mTempStock)
    If Trim(txtbatch.text) = "" Then txtbatch.text = FindValue("select isnull(max(batch),'') as batch from stock where branch='" + gBranch + "' and Qty>0 and Batch<>''")
    If Trim(txtbatch.text) <> "" Then txtbatch.text = Val(txtbatch.text) + 1
End Function

Private Function SaveData()
    Dim mTouchValue As String
    Dim mTouchdate As String
    Dim mtime As String, mDelyCode As String
    
    
    Dim mAltSno As String, mOano As String, mDelyAltSno As String
    'Added for Address sno from Po By Ritesh on 19-Jan-2012
    mOano = FindValue("Select Distinct OrdNumber From " + mTempStock + "")
    
    mAltSno = FindValue("Select AltAddress From Orders Where Branch='" + gBranch + "' And  Yearcode+Type+Prefix+Srl in (Select Yearcode+Type+Prefix+Srl From ORdersstk Where Branch='" + gBranch + "' Yearcode+Type+Prefix+Sno+Srl in (Select Distinct OrdNumber From " + mTempStock + ")) ")
    
    'Added for Address sno from Po By Ritesh on 18-Feb-2012
   ' mDelyAltSno = FindValue("Select DelyAltAdd From Orders Where Branch='" + gBranch + "' And  Yearcode = Left('" + mOano + "',11) And Type = SubString('" + mOano + "',12,3) And Prefix = SubString('" + mOano + "',15,8) and Srl = Right('" + mOano + "',6)")
    '-----
    
    mDelyAltSno = FindValue("Select DelyAltAdd From Orders Where Branch='" + gBranch + "' And  Yearcode+Type+Prefix+Srl in (Select Yearcode+Type+Prefix+Srl From ORdersstk Where Branch='" + gBranch + "' Yearcode+Type+Prefix+Sno+Srl in (Select Distinct OrdNumber From " + mTempStock + ")) ")
    
    mDelyCode = FindValue("Select IsNull(Code,'') From Master where Name='" + cmbBuyer.text + "'")
    mDelyCode = IIf(mDelyCode = "", mpartycode, mDelyCode)
    
    Me.MousePointer = vbHourglass
    
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select getdate() as touchdate", CnnDatabase, adOpenStatic, adLockReadOnly
    mTouchdate = Format(rsStock.Fields("touchdate"), "dd/mm/yyyy")
    mTouchValue = Format(rsStock.Fields("touchdate"), "hh:mm:ss")
    mTouchValue = Mid(mTouchdate, 7, 4) + Mid(mTouchdate, 4, 2) + Mid(mTouchdate, 1, 2) + Mid(mTouchValue, 1, 2) + Mid(mTouchValue, 4, 2)
    mTouchdate = rsStock.Fields("touchdate")
    rsStock.Close
    
    Dim mDate As String, mbatch As String
    mDate = Format(datedoc.mDocDate, "DD-MMM-YYYY")
    mbatch = ""
    
    lblmfg.Caption = FindValue("Select IsNull(sum(Qty),0) as Qty from " + mTempStock)
    lblmfg2.Caption = FindValue("Select IsNull(sum(Qty2),0) as Qty2 from " + mTempStock)
    rsStock.CursorLocation = adUseClient
    'Added for Batch no update Sno wise By Ritesh on 09-Feb-2012
    rsStock.Open "Select * from  " + mTempStock + "   Order By Sno", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    'rsStock.Open "select * from " + mTempStock + , cnnDataBase, adOpenKeyset, adLockPessimistic, adCmdText"
    If rsStock.EOF = False Then
        rsStock.MoveFirst
        Do While rsStock.EOF = False
            rsStock!QCDone = 1
            rsStock!NotInStock = 0
            If FindValue("Select IsNull(QAReqd,0) From ItemMaster where Code='" + rsStock!Code + "'") = True Then
                rsStock!QCRequire = 1
                rsStock!QCDone = 0
                rsStock!NotInStock = 1
            End If
            If FindValue("Select IsNull(NonStock,0) From DocTypes where Code='" + mtype + "' And Branch = '" + gBranch + "'") = True Then
                rsStock!NotInStock = 1
            End If
            If mAuthoReq = "True" Then
                rsStock!NotInStock = 1
                rsStock!Authorise = "N00"
            End If
'            If UCase(Entrymode) = "ADD" Then
'                mBatchReq = FindValue("select BatchReq from ItemMaster where code='" + rsStock!Code + "'")
'                If mBatchReq = True Then
'                    If Trim(rsStock!Batch) = "" Then
'                        If mbatch = "" Then
'                            'mbatch = Findvalue("SELECT IsNull(MAX(CAST(Batch AS Integer)),0) AS mval From stock WHERE (Branch = 'HO') AND (Qty > 0) and YearCode='" + gYearCode + "' and Batch<>'' and SubType in ('FS','MP','IC','RP','NS','IA')", "batch")
'                            mbatch = FindValue("SELECT IsNull(MAX(CAST(Batch AS Integer)),0) AS mval From stock WHERE  branch='" + gBranch + "' and (Qty > 0) and Batch<>''")
'                            If mbatch = "" Then
'                                mbatch = FindValue("SELECT IsNull(MAX(CAST(Batch AS Integer)),0) AS mval From stock WHERE   branch='" + gBranch + "' and  (Qty > 0) and Batch<>''")
'                            End If
'                        End If
'                        mbatch = Trim(Str(Val(mbatch) + 1))
'                        rsStock!Batch = mbatch
'                    End If
'                Else
'                    rsStock!Batch = ""
'                End If
'            End If
            rsStock.Update
            rsStock.MoveNext
        Loop
    End If
    rsStock.Close
    
    Dim mQty As Currency
    Dim mQty2 As Currency
    mQty = Val(lblmfg.Caption)
    mQty2 = Val(lblmfg2.Caption)
    
    Dim mTaxPct As Integer
    Dim mAddTaxPct As Integer
    Dim mSurchargePct As Integer
    mTaxPct = FindValue("Select Pct From TaxMaster where Scope='P' and code='" + cmbtaxcode.text + "'")
    mAddTaxPct = FindValue("Select Pct From TaxMaster where Scope='P' and code='" + cmbtaxcode.text + "'")
    mSurchargePct = FindValue("Select Surcharge From TaxMaster where Scope='P' and code='" + cmbtaxcode.text + "'")
    
    CnnDatabase.BeginTrans
    
    If UCase(Entrymode) = "EDIT" Then
        rsStock.CursorLocation = adUseClient
        rsStock.Open "delete from purchase where yearcode='" + gYearcode + "' And Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", CnnDatabase, adOpenKeyset, adLockPessimistic
        rsStock.CursorLocation = adUseClient
        rsStock.Open "delete from stock where yearcode='" + gYearcode + "' And Branch='" + gBranch + "'  and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", CnnDatabase, adOpenKeyset, adLockPessimistic
        rsStock.CursorLocation = adUseClient
        rsStock.Open "delete from StockQC where yearcode='" + gYearcode + "' And Branch='" + gBranch + "'   and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", CnnDatabase, adOpenKeyset, adLockPessimistic
        rsStock.CursorLocation = adUseClient
        rsStock.Open "delete from [addon@d] where yearcode='" + gYearcode + "' And Branch='" + gBranch + "'   and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", CnnDatabase, adOpenKeyset, adLockPessimistic
        rsStock.CursorLocation = adUseClient
        rsStock.Open "delete from addonIc where yearcode='" + gYearcode + "' And Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", CnnDatabase, adOpenKeyset, adLockPessimistic
        rsStock.CursorLocation = adUseClient
        rsStock.Open "delete from HPCRLabour where yearcode='" + gYearcode + "' And Branch='" + gBranch + "'  and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", CnnDatabase, adOpenKeyset, adLockPessimistic
        rsStock.CursorLocation = adUseClient
        rsStock.Open "delete from stockexcise where yearcode='" + gYearcode + "' And Branch='" + gBranch + "'   and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", CnnDatabase, adOpenKeyset, adLockPessimistic
    End If
    Dim mAmt2 As String, mAmt3 As String, mAmt4 As String, mAmt5 As String, mAmt6 As String, mAmt7 As String, mAmt8 As String
    
'    If mVal1 = "V002" Then
'       mAmt2 = IIf(Val(mEqAmtAdd1) <> 0, Val(mEqAmtAdd1), Val(mEQAmtLess1))
'    ElseIf mVal1 = "V003" Then
'       mAmt3 = IIf(Val(mEqAmtAdd1) <> 0, Val(mEqAmtAdd1), Val(mEQAmtLess1))
'    ElseIf mVal1 = "V004" Then
'       mAmt4 = IIf(Val(mEqAmtAdd1) <> 0, Val(mEqAmtAdd1), Val(mEQAmtLess1))
'    ElseIf mVal1 = "V005" Then
'       mAmt5 = IIf(Val(mEqAmtAdd1) <> 0, Val(mEqAmtAdd1), Val(mEQAmtLess1))
'    ElseIf mVal1 = "V006" Then
'       mAmt6 = IIf(Val(mEqAmtAdd1) <> 0, Val(mEqAmtAdd1), Val(mEQAmtLess1))
'    ElseIf mVal1 = "V007" Then
'       mAmt7 = IIf(Val(mEqAmtAdd1) <> 0, Val(mEqAmtAdd1), Val(mEQAmtLess1))
'    ElseIf mVal1 = "V008" Then
'       mAmt8 = IIf(Val(mEqAmtAdd1) <> 0, Val(mEqAmtAdd1), Val(mEQAmtLess1))
'    End If
'
'    If mVal2 = "V002" Then
'       mAmt2 = IIf(Val(mEqAmtAdd2) <> 0, Val(mEqAmtAdd2), Val(mEQAmtLess2))
'    ElseIf mVal2 = "V003" Then
'       mAmt3 = IIf(Val(mEqAmtAdd2) <> 0, Val(mEqAmtAdd2), Val(mEQAmtLess2))
'    ElseIf mVal2 = "V004" Then
'       mAmt4 = IIf(Val(mEqAmtAdd2) <> 0, Val(mEqAmtAdd2), Val(mEQAmtLess2))
'    ElseIf mVal2 = "V005" Then
'       mAmt5 = IIf(Val(mEqAmtAdd2) <> 0, Val(mEqAmtAdd2), Val(mEQAmtLess2))
'    ElseIf mVal2 = "V006" Then
'       mAmt6 = IIf(Val(mEqAmtAdd2) <> 0, Val(mEqAmtAdd2), Val(mEQAmtLess2))
'    ElseIf mVal2 = "V007" Then
'       mAmt7 = IIf(Val(mEqAmtAdd2) <> 0, Val(mEqAmtAdd2), Val(mEQAmtLess2))
'    ElseIf mVal2 = "V008" Then
'       mAmt8 = IIf(Val(mEqAmtAdd2) <> 0, Val(mEqAmtAdd2), Val(mEQAmtLess2))
'    End If
'
'    If mval3 = "V002" Then
'       mAmt2 = IIf(Val(mEqAmtAdd3) <> 0, Val(mEqAmtAdd3), Val(mEQAmtLess3))
'    ElseIf mval3 = "V003" Then
'       mAmt3 = IIf(Val(mEqAmtAdd3) <> 0, Val(mEqAmtAdd3), Val(mEQAmtLess3))
'    ElseIf mval3 = "V004" Then
'       mAmt4 = IIf(Val(mEqAmtAdd3) <> 0, Val(mEqAmtAdd3), Val(mEQAmtLess3))
'    ElseIf mval3 = "V005" Then
'       mAmt5 = IIf(Val(mEqAmtAdd3) <> 0, Val(mEqAmtAdd3), Val(mEQAmtLess3))
'    ElseIf mval3 = "V006" Then
'       mAmt6 = IIf(Val(mEqAmtAdd3) <> 0, Val(mEqAmtAdd3), Val(mEQAmtLess3))
'    ElseIf mval3 = "V007" Then
'       mAmt7 = IIf(Val(mEqAmtAdd3) <> 0, Val(mEqAmtAdd3), Val(mEQAmtLess3))
'    ElseIf mval3 = "V008" Then
'       mAmt8 = IIf(Val(mEqAmtAdd3) <> 0, Val(mEqAmtAdd3), Val(mEQAmtLess3))
'    End If
'
'    If mVal4 = "V002" Then
'        mAmt2 = IIf(Val(mEqAmtAdd4) <> 0, Val(mEqAmtAdd4), Val(mEQAmtLess4))
'    ElseIf mVal4 = "V003" Then
'        mAmt3 = IIf(Val(mEqAmtAdd4) <> 0, Val(mEqAmtAdd4), Val(mEQAmtLess4))
'    ElseIf mVal4 = "V004" Then
'        mAmt4 = IIf(Val(mEqAmtAdd4) <> 0, Val(mEqAmtAdd4), Val(mEQAmtLess4))
'    ElseIf mVal4 = "V005" Then
'        mAmt5 = IIf(Val(mEqAmtAdd4) <> 0, Val(mEqAmtAdd4), Val(mEQAmtLess4))
'    ElseIf mVal4 = "V006" Then
'        mAmt6 = IIf(Val(mEqAmtAdd4) <> 0, Val(mEqAmtAdd4), Val(mEQAmtLess4))
'    ElseIf mVal4 = "V007" Then
'        mAmt7 = IIf(Val(mEqAmtAdd4) <> 0, Val(mEqAmtAdd4), Val(mEQAmtLess4))
'    ElseIf mVal4 = "V008" Then
'        mAmt8 = IIf(Val(mEqAmtAdd4) <> 0, Val(mEqAmtAdd4), Val(mEQAmtLess4))
'    End If
'
'    If mval5 = "V002" Then
'       mAmt2 = IIf(Val(mEqAmtAdd5) <> 0, Val(mEqAmtAdd5), Val(mEQAmtLess5))
'    ElseIf mval5 = "V003" Then
'       mAmt3 = IIf(Val(mEqAmtAdd5) <> 0, Val(mEqAmtAdd5), Val(mEQAmtLess5))
'    ElseIf mval5 = "V004" Then
'       mAmt4 = IIf(Val(mEqAmtAdd5) <> 0, Val(mEqAmtAdd5), Val(mEQAmtLess5))
'    ElseIf mval5 = "V005" Then
'       mAmt5 = IIf(Val(mEqAmtAdd5) <> 0, Val(mEqAmtAdd5), Val(mEQAmtLess5))
'    ElseIf mval5 = "V006" Then
'       mAmt6 = IIf(Val(mEqAmtAdd5) <> 0, Val(mEqAmtAdd5), Val(mEQAmtLess5))
'    ElseIf mval5 = "V007" Then
'       mAmt7 = IIf(Val(mEqAmtAdd5) <> 0, Val(mEqAmtAdd5), Val(mEQAmtLess5))
'    ElseIf mval5 = "V008" Then
'       mAmt8 = IIf(Val(mEqAmtAdd5) <> 0, Val(mEqAmtAdd5), Val(mEQAmtLess5))
'    End If
'
'    If mVal6 = "V002" Then
'       mAmt2 = IIf(Val(mEqAmtAdd6) <> 0, Val(mEqAmtAdd6), Val(mEQAmtLess6))
'    ElseIf mVal6 = "V003" Then
'       mAmt3 = IIf(Val(mEqAmtAdd6) <> 0, Val(mEqAmtAdd6), Val(mEQAmtLess6))
'    ElseIf mVal6 = "V004" Then
'       mAmt4 = IIf(Val(mEqAmtAdd6) <> 0, Val(mEqAmtAdd6), Val(mEQAmtLess6))
'    ElseIf mVal6 = "V005" Then
'       mAmt5 = IIf(Val(mEqAmtAdd6) <> 0, Val(mEqAmtAdd6), Val(mEQAmtLess6))
'    ElseIf mVal6 = "V006" Then
'       mAmt6 = IIf(Val(mEqAmtAdd6) <> 0, Val(mEqAmtAdd6), Val(mEQAmtLess6))
'    ElseIf mVal6 = "V007" Then
'       mAmt7 = IIf(Val(mEqAmtAdd6) <> 0, Val(mEqAmtAdd6), Val(mEQAmtLess6))
'    ElseIf mVal6 = "V008" Then
'       mAmt8 = IIf(Val(mEqAmtAdd6) <> 0, Val(mEqAmtAdd6), Val(mEQAmtLess6))
'    End If
'
'
'    If mAmt2 = "" Then mAmt2 = 0
'    If mAmt3 = "" Then mAmt3 = 0
'    If mAmt4 = "" Then mAmt4 = 0
'    If mAmt5 = "" Then mAmt5 = 0
'    If mAmt6 = "" Then mAmt6 = 0
'    If mAmt7 = "" Then mAmt7 = 0
'    If mAmt8 = "" Then mAmt8 = 0
    
    Dim mAuthorise As String
    mAuthorise = IIf(mAuthoReq = "True", "N00", "A00")
    'Purchase table
   ' mAuthorise = "N00"
'    msqlstr = "insert into purchase"
'    msqlstr = msqlstr + " (AddTax2,CurrName,CurrRate,MainType,SubType,Type,Prefix,Srl,Amt,Amt1,TaxCode,Val1,TaxAmt,Taxable,Cess,SurCharge,RoundOff,Code,DocDate,"
'    msqlstr = msqlstr + "  BillNumber,BillDate,Qty,Branch,AddTax,zQty,CrPeriod,ChlnDate,Narr,AltAddress,DelyAltAdd,TouchValue,Authorise,AuthIds,YearCode,DelyCode,aSurcharge,HWSerial,ExcAmt,Qty2,Cancelled,CessAmt,HWSERIAL2,EnteredBy,VAL2,VAL3,VAL4,VAL5,VAL6,VAL7,Amt2,Amt3,Amt4,Amt5,Amt6,Amt7) values"
'    msqlstr = msqlstr + " (" + Trim(Str(Val(txtaddtax2.text))) + ",'" + LblCurrName.Caption + "'," & LBLCURRATE.text & ",     'PR',   'IC',  '" + mType + "','" + mprefix + "','" + msrl + "'," + Trim(Str(Val(txtbillamt.text))) + "," + Trim(Str(Val(txtamt1.text))) + ",'" + cmbtaxcode.text + "'," + Trim(Str(Val(txtamt1.text))) + "," + Trim(Str(Val(txttax.text))) + "," + Trim(Str(Val(txttaxable.text))) + "," + Trim(Str(Val(txtcess.text))) + "," + Trim(Str(Val(txtsurcharge.text))) + "," + Trim(Str(Val(txtroundoff.text))) + ",'" + mpartycode + "','" + mDate + "',"
'    msqlstr = msqlstr + " '" + txtchlnnumber.text + "','" + Format(datechallan.mDocDate, "mm/dd/yyyy") + "'," + Trim(Str(mQty)) + ",'" + gBranch + "'," + Trim(Str(Val(txtaddtax.text))) + ",'" + Trim(Str(mQty)) + "'," + Trim(Str(Val(txtcrperiod.text))) + ",'" + mDate + "','" + IIf(txtnarr.text <> "", txtnarr.text, "") + "','" + mAltSno + "','" + mDelyAltSno + "'," + Trim(Str(mTouchValue)) + ",'" + mAuthorise + " ','" + gUser + "','" + gYearcode + "' ,'" + mDelyCode + "',     0,   '" + gHWSerial + "'," + Trim(Str(Val(txtexciseamt.text))) + "," + Trim(Str(mQty2)) + ",  0," + Trim(Str(Val(txtcess.text))) + ",'" + gHWSerial2 + "', '" + gUser + "',"
'    msqlstr = msqlstr + " Cast(" + mAmt2 + " as Money),Cast(" + mAmt3 + " as Money),Cast(" + mAmt4 + " as Money),Cast(" + mAmt5 + " as Money),Cast(" + mAmt6 + " as Money),cast(" + mAmt7 + " as money),Cast(" + mAmt2 + " as Money),Cast(" + mAmt3 + " as Money),Cast(" + mAmt4 + " as Money),Cast(" + mAmt5 + " as Money),Cast(" + mAmt6 + " as Money),cast(" + mAmt7 + " as money))"
'
'    CnnDatabase.Execute msqlstr
'
    Dim rsData As New ADODB.Recordset
    
    With rsData
        'Purchase/Sales Table
        OpenRsAdd rsData, "Purchase", ""
        .AddNew
        NullValueCheck rsData
        !Addtax2 = Val(txtaddtax2.text)
        !CurrName = LblCurrName.Caption
        !CurrRate = Val(LBLCURRATE.text)
        !MainType = "PR"
        !SubType = "IC"
        !Type = mtype
        !Prefix = mprefix
        !Srl = msrl
        !Amt = Val(txtbillamt.text)
        !TaxCode = cmbtaxcode.text
        !TaxAmt = Val(txttax.text)
        !Taxable = Val(txttaxable.text)
        !Cess = Val(txtcess.text)
        !SurCharge = Val(txtsurcharge.text)
        !RoundOff = Val(txtroundoff.text)
        !Code = mpartycode
        !DocDate = Format(mDate, "DD-MMM-YYYY")
        !BillNumber = txtchlnnumber.text
        !BillDate = Format(datechallan.mDocDate, "DD-MMM-YYYY")
        !Qty = Val(mQty)
        !Branch = gBranch
        !AddTax = Val(txtaddtax.text)
        !zQty = Val(mQty)
        !CrPeriod = Val(txtcrperiod.text)
        !ChlnDate = Format(mDate, "DD-MMM-YYYY")
        !Narr = txtnarr.text
        !AltAddress = Val(mAltSno)
        !DelyAltAdd = Val(mDelyAltSno)
        !TouchValue = mTouchValue
        !Authorise = mAuthorise
        !AuthIds = gUser
        !YearCode = gYearcode
        !DelyCode = mDelyCode
        !aSurcharge = 0
        !HWSerial = gHWSerial
        !ExcAmt = Val(txtexciseamt.text)
        !Qty2 = Val(mQty2)
        !Cancelled = 0
        !CessAmt = Val(txtcess.text)
        !HWSERIAL2 = gHWSerial2
        !EnteredBy = gUser

        For i = 1 To GridCharges.Rows - 1
            If gSubtype = "NP" Then
                .Fields("Amt" + CStr(Val(Right(GridCharges.TextMatrix(i, 0), 3)))) = Val(GridCharges.TextMatrix(i, 5)) * -1
                .Fields("Val" + CStr(Val(Right(GridCharges.TextMatrix(i, 0), 3)))) = Val(GridCharges.TextMatrix(i, 5)) * -1
            Else
                .Fields("Amt" + CStr(Val(Right(GridCharges.TextMatrix(i, 0), 3)))) = Val(GridCharges.TextMatrix(i, 5))
                .Fields("Val" + CStr(Val(Right(GridCharges.TextMatrix(i, 0), 3)))) = Val(GridCharges.TextMatrix(i, 5))
            End If
        Next
        .Update
        .Close
        
    End With
    
    'Stock
    msqlstr = "update " + mTempStock + " set Branch='" + gBranch + "',yearcode='" + gYearcode + "',party='" + mpartycode + "',"
    msqlstr = msqlstr + "maintype='PR',subtype='IC',type='" + mtype + "',prefix='" + mprefix + "',srl='" + msrl + "',docdate='" + mDate + "',"
    msqlstr = msqlstr + "billnumber='" + txtchlnnumber.text + "',billdate='" + Format(datechallan.mDocDate, "DD-MMM-YYYY") + "',"
    msqlstr = msqlstr + "salesman='" + mSalesman + "',crperiod=" + Trim(Str(Val(txtcrperiod.text))) + ",touchvalue=" + Trim(Str(mTouchValue)) + ",authids='" + gUser + "',"
    msqlstr = msqlstr + "TaxCode='" + cmbtaxcode.text + "',"
    msqlstr = msqlstr + "TaxAmt=" + CStr(IIf(mTaxPct = 0, 0, "round(Amt*" + Trim(Str(mTaxPct)) + "/100,2)")) + ","
    msqlstr = msqlstr + "AddTax=" + CStr(IIf(mTaxPct = 0, 0, "round(Amt*" + Trim(Str(mAddTaxPct)) + "/100,2)")) + ","
    msqlstr = msqlstr + "Surcharge=" + CStr(IIf(mTaxPct = 0, 0, "round(Amt*" + Trim(Str(mSurchargePct)) + "/100,2)")) + ","
    msqlstr = msqlstr + "Qty2=Qty2,"
    msqlstr = msqlstr + "Unit2=(case when Ltrim(Rtrim(Unit2))='' then Unit else Unit2 end)"
    
    CnnDatabase.Execute msqlstr
    
    CnnDatabase.Execute "Update " + mTempStock + " set firstsno=1 where sno=(select min(sno) from " + mTempStock + " as a)"
    
    CnnDatabase.Execute "insert into stock select * from " + mTempStock
    
'        'Advance lic
'        rsStock.Open "Select StockSerial,isnull(Sum(Qty),0) as Qty,isnull(Sum(Amt/CurrRate),0) as USD,isnull(Sum(Amt/Currrate),0) as AmtINR From " + mTempStock + " Where StockSerial<>''  And StockSerial<> 'Duty Drawback' and StockSerial<>'No Use' and StockSerial<>'No Use.' Group By StockSerial", CnnDatabase, adOpenKeyset, adLockReadOnly
'        If rsStock.EOF <> True Then
'            Do While rsStock.EOF <> True
'                Dim mLicQty As String, mLicImpQty As String, mLicOD As String, mQtyImp As String
'                mLicQty = FindValue("Select Sum(Qty) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                mLicOD = FindValue("Select OD From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                mQtyImp = FindValue("Select Sum(QtyImp) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                If mLicQty <> "" Then
'                    If Val(mLicOD) >= 42 Then
'                        mLicImpQty = Round(mLicQty * 135 / 100, 2)
'                    Else
'                        mLicImpQty = Round(mLicQty * 118 / 100, 2)
'                    End If
'                End If
'                If UCase(gEntrymode) = "EDIT" Then
'                    If Val(mQtyImp) + Val(rsStock!Qty - mQtyImp) > Val(mLicImpQty) Then
'                        MsgBox "Qty not allow more than License Allowed qty Lic No is " + rsStock!StockSerial + "", vbOKOnly + vbCritical
'                        CnnDatabase.RollbackTrans
'                        rsStock.Close
'                        Exit Function
'                    Else
'                        If UCase(gEntrymode) = "EDIT" Then
'                            'CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp - '" & Val(rsStock!Qty) & "',AmtImpINR =AmtImpINR + '" & Val(rsStock!AmtInr) & "',AmtImpUSD =AmtImpUSD + '" & Val(rsStock!USD) & "' Where LicNo ='" + rsStock!StockSerial + "'"
'                           Dim mStr As String
'                           mStr = "Update AdvanceLic Set QtyImp = QtyImp + (" & Val(rsStock!Qty) & "- " & Val(mQtyImp) & "),AmtImpINR =AmtImpINR + '" & Val(rsStock!AmtInr) & "',AmtImpUSD =AmtImpUSD + '" & Val(rsStock!USD) & "' Where LicNo ='" + rsStock!StockSerial + "'"
'                           CnnDatabase.Execute mStr
'                        Else
'                            CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + '" & Val(rsStock!Qty) & "',AmtImpINR =AmtImpINR + '" & Val(rsStock!AmtInr) & "',AmtImpUSD =AmtImpUSD + '" & Val(rsStock!USD) & "' Where LicNo ='" + rsStock!StockSerial + "'"
'                        End If
'                    End If
'                Else
'                    If Val(mQtyImp) + Val(rsStock!Qty) > Val(mLicImpQty) Then
'                        MsgBox "Qty not allow more than License Allowed qty Lic No is " + rsStock!StockSerial + "", vbOKOnly + vbCritical
'                        CnnDatabase.RollbackTrans
'                        rsStock.Close
'                        Exit Function
'                    Else
'                        If UCase(gEntrymode) = "EDIT" Then
'                            CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp - '" & Val(rsStock!Qty) & "',AmtImpINR =AmtImpINR + '" & Val(rsStock!AmtInr) & "',AmtImpUSD =AmtImpUSD + '" & Val(rsStock!USD) & "' Where LicNo ='" + rsStock!StockSerial + "'"
'                            CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + '" & Val(rsStock!Qty) & "',AmtImpINR =AmtImpINR + '" & Val(rsStock!AmtInr) & "',AmtImpUSD =AmtImpUSD + '" & Val(rsStock!USD) & "' Where LicNo ='" + rsStock!StockSerial + "'"
'                        Else
'                            CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + '" & Val(rsStock!Qty) & "',AmtImpINR =AmtImpINR + '" & Val(rsStock!AmtInr) & "',AmtImpUSD =AmtImpUSD + '" & Val(rsStock!USD) & "' Where LicNo ='" + rsStock!StockSerial + "'"
'                        End If
'                    End If
'                End If
'                rsStock.MoveNext
'            Loop
'        End If
'        rsStock.Close
'
'        rsStock.Open "Select StockSerial,isnull(Sum(Qty),0) as Qty,isnull(Sum(Amt),0) as Amt From " + mTempStock + " Where StockSerial<>'' Group By StockSerial", CnnDatabase, adOpenKeyset, adLockReadOnly
'        If rsStock.EOF <> True Then
'            Do While rsStock.EOF <> True
'                Dim mLicQty As String, mLicImpQty As String, mLicOD As String, mQtyImp As String
'                Dim mLicImpValue As String, mImpValue As String, mLicImportedAmt As String
'                Dim mRs As New ADODB.Recordset
'                mRs.Open "Select OD,sum(Qty) as LicQty,Sum(QtyImp) as QtyImp,Sum(AmtImpInr) as AmtImp,Sum(AMt) as Amt From  AdvanceLic Where LicNo='" + rsStock!StockSerial + "' Group by OD", CnnDatabase, adOpenKeyset
'                If mRs.EOF <> True Then
'                    mLicQty = mRs!licQty
'                    mLicOD = mRs!OD
'                    mQtyImp = mRs!QtyImp
'                    mImpValue = mRs!AmtImp
'                    mLicImpValue = mRs!Amt
'                End If
'                mRs.Close
'                'mLicQty = FindValue("Select Sum(Qty) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                'mLicOD = FindValue("Select OD From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                'mQtyImp = FindValue("Select Sum(QtyImp) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                'mQtyImp = FindValue("Select Sum(QtyImp) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                If mLicImpValue <> "" Then
'                    If Val(mLicOD) >= 42 Then
'                        mLicImportedAmt = Round(mLicImpValue * 86.95 / 100, 2)
'                    Else
'                        mLicImportedAmt = Round(mLicImpValue * 86.95 / 100, 2)
'                    End If
'                End If
'                If Val(mImpValue) + Val(rsStock!Amt) > Val(mLicImportedAmt) Then
'                    MsgBox "Amt not allow more than License Allowed Amt Lic No is " + rsStock!StockSerial + "", vbOKOnly + vbCritical
'                    rsStock.Close
'                    Exit Sub
'                Else
'                    CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + " + rsStock!Qty + " Where LicNo ='" + rsStock!StockSerial + "'"
'                End If
'                If mLicQty <> "" Then
'                    If Val(mLicOD) >= 42 Then
'                        mLicImpQty = Round(mLicQty * 135 / 100, 2)
'                    Else
'                        mLicImpQty = Round(mLicQty * 118 / 100, 2)
'                    End If
'                End If
'                If Val(mQtyImp) + Val(rsStock!Qty) > Val(mLicImpQty) Then
'                    MsgBox "Qty not allow more than License Allowed qty Lic No is " + rsStock!StockSerial + "", vbOKOnly + vbCritical
'                    rsStock.Close
'                    Exit Sub
'                Else
'                    CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + " + rsStock!Qty + " Where LicNo ='" + rsStock!StockSerial + "'"
'                End If
'                rsStock.MoveNext
'            Loop
'        End If
'        rsStock.Close
'
    
    
    'StockOs
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from " + mTempStock, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        rsPurch.CursorLocation = adUseClient
        rsPurch.Open "select * from stockos where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        rsStock.MoveFirst
        Do Until rsStock.EOF
            With rsPurch
                .AddNew
                NullValueChange rsPurch
                .Fields("YearCode") = rsStock.Fields("Yearcode")
                .Fields("Srl") = rsStock.Fields("Srl")
                .Fields("Sno") = rsStock.Fields("Sno")
                .Fields("CurrName") = rsStock.Fields("CurrName")
                .Fields("CurrRate") = rsStock.Fields("CurrRate")
                .Fields("DocDate") = rsStock.Fields("DocDate")
                .Fields("Code") = rsStock.Fields("Code")
                .Fields("Qty") = rsStock.Fields("Qty")
                .Fields("Rate") = rsStock.Fields("Rate")
                .Fields("Disc") = rsStock.Fields("Disc")
                .Fields("Amt") = rsStock.Fields("Amt")
                .Fields("Party") = rsStock.Fields("Party")
                .Fields("Store") = rsStock.Fields("Store")
                .Fields("MainType") = rsStock.Fields("MainType")
                .Fields("SubType") = rsStock.Fields("SubType")
                .Fields("Type") = rsStock.Fields("Type")
                .Fields("Prefix") = rsStock.Fields("Prefix")
                .Fields("OrdNumber") = rsStock.Fields("OrdNUmber")
                .Fields("Narr") = rsStock.Fields("Narr")
                .Fields("NotInStock") = rsStock.Fields("NotinStock")
                .Fields("Branch") = rsStock.Fields("Branch")
                .Fields("PerUnit") = rsStock.Fields("PerUnit")
                .Fields("zQty") = rsStock.Fields("Zqty")
                .Fields("Unit") = rsStock.Fields("Unit")
                .Fields("DiscAmt") = rsStock.Fields("DiscAmt")
                .Fields("ChlnNumber") = rsStock.Fields("ChlnNumber")
                .Fields("RatePer") = rsStock.Fields("RatePer")
                .Fields("Batch") = rsStock.Fields("Batch")
                .Fields("ExpDate") = rsStock.Fields("ExpDate")
                .Fields("MfgDate") = rsStock.Fields("MfgDate")
                .Fields("MRP") = rsStock.Fields("MRP")
                .Fields("ChlnDate") = rsStock.Fields("ChlnDate")
                .Fields("OrdDate") = rsStock.Fields("OrdDate")
                .Fields("NewRate") = rsStock.Fields("NewRate")
                .Fields("QCQty") = rsStock.Fields("QCQty")
                .Fields("OnHold") = rsStock.Fields("OnHold")
                .Fields("PolicyR") = rsStock.Fields("PolicyR")
                .Fields("PolicyC") = rsStock.Fields("PolicyC")
                .Fields("PolicyE") = rsStock.Fields("PolicyE")
                .Fields("PolicyQ") = rsStock.Fields("PolicyQ")
                .Fields("AddTax2") = rsStock.Fields("AddTax2")
                .Fields("SalesMan") = rsStock.Fields("Salesman")
                .Fields("TaxCode") = rsStock.Fields("TaxCode")
                .Fields("TaxAmt") = rsStock.Fields("TaxAmt")
                .Fields("AddTax") = rsStock.Fields("AddTax")
                .Fields("SurCharge") = rsStock.Fields("Surcharge")
                .Fields("Cess") = rsStock.Fields("Cess")
                .Fields("Taxable") = rsStock.Fields("Taxable")
                .Fields("WasteFlag") = rsStock.Fields("WasteFlag")
                .Fields("ExciseAs") = rsStock.Fields("ExciseAs")
                .Fields("ActualQty") = rsStock.Fields("ActualQty")
                .Fields("AcceptedQty") = rsStock.Fields("AcceptedQty")
                .Fields("RejectedQty") = rsStock.Fields("RejectedQty")
                .Fields("Reason") = rsStock.Fields("Reason")
                .Fields("CrPeriod") = rsStock.Fields("CrPeriod")
                .Fields("ProcessStage") = rsStock.Fields("ProcessStage")
                .Fields("OrdAnnex") = rsStock.Fields("OrdAnnex")
                .Fields("ChlnAnnex") = rsStock.Fields("ChlnAnnex")
                .Fields("Wt") = rsStock.Fields("Wt")
                .Fields("PendingWt") = rsStock.Fields("PendingWt")
                .Fields("Stocktran") = rsStock.Fields("StockTran")
                .Fields("Pending") = rsStock.Fields("Pending")
                 Dim Altunit As String
                Altunit = ""
                Altunit = FindValue("Select isnull(SecondUnit,0) From ItemMaster where Code='" + rsStock!Code + "'")
                If Altunit = True Then
                    .Fields("Qty2") = rsStock.Fields("Qty2")
                Else
                    .Fields("Qty2") = rsStock.Fields("Qty2")
                End If
                .Fields("Unit2") = rsStock.Fields("Unit2")
                .Fields("RateOn") = rsStock.Fields("RateOn")
                .Fields("Audited") = rsStock.Fields("Audited")
                .Fields("WONumber") = rsStock.Fields("WONumber")
                .Fields("InvoiceQty") = rsStock.Fields("InvoiceQty")
                .Fields("ReasonCode") = rsStock.Fields("ReasonCode")
                .Fields("TouchValue") = rsStock.Fields("Touchvalue")
                .Fields("Authorise") = rsStock.Fields("Authorise")
                .Fields("AuthIds") = rsStock.Fields("AuthIds")
                .Fields("Discount") = rsStock.Fields("Discount")
                .Fields("NewRateEntry") = rsStock.Fields("NewRateEntry")
                .Fields("NewRateLink") = rsStock.Fields("NewRateLink")
                .Fields("QCRequire") = rsStock.Fields("QCRequire")
                .Fields("PolicyD") = rsStock.Fields("PolicyD")
                .Fields("PolicyT") = rsStock.Fields("PolicyT")
                .Fields("PolicyS") = rsStock.Fields("PolicyS")
                .Fields("HoldReason") = rsStock.Fields("HoldReason")
               
                .Fields("QtyEqsn") = rsStock.Fields("QtyEqsn")
                .Fields("QCDone") = rsStock.Fields("QcDone")
                .Fields("AgreementNumber") = rsStock.Fields("AgreementNumber")
                .Fields("HWSerial") = rsStock.Fields("HWSerial")
                .Fields("Factor") = rsStock.Fields("Factor")
                .Fields("zQty1") = rsStock.Fields("Zqty1")
                .Fields("zQty2") = rsStock.Fields("Zqty2")
                .Fields("zQty3") = rsStock.Fields("ZQty3")
                .Fields("FirstSno") = rsStock.Fields("FirstSno")
                .Fields("PolicyH") = rsStock.Fields("PolicyH")
                .Fields("HWSERIAL2") = rsStock.Fields("HWSerial2")
                .Fields("ChgPer1") = rsStock.Fields("ChgPer1")
                .Fields("ChgAmt1") = rsStock.Fields("ChgAmt1")
                .Fields("ChgPer2") = rsStock.Fields("ChgPer2")
                .Fields("ChgAmt2") = rsStock.Fields("ChgAmt2")
                .Fields("ChgPer3") = rsStock.Fields("ChgPer3")
                .Fields("ChgAmt3") = rsStock.Fields("ChgAmt3")
                .Fields("ChgPer4") = rsStock.Fields("ChgPer4")
                .Fields("ChgAmt4") = rsStock.Fields("ChgAmt4")
                .Fields("ChgPer5") = rsStock.Fields("ChgPer5")
                .Fields("ChgAmt5") = rsStock.Fields("ChgAmt5")
                '.Fields("UnitRate") = rsStock.Fields("UnitRate")
                .Fields("EnteredBy") = rsStock.Fields("EnteredBy")
                rsAllocation.CursorLocation = adUseClient
                rsAllocation.Open "select name from allocations group by name", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
                If rsAllocation.EOF = False Then
                    rsAllocation.MoveFirst
                    Do Until rsAllocation.EOF
                        .Fields("X" + rsAllocation.Fields("name")) = rsStock.Fields("X" + rsAllocation.Fields("name"))
                        rsAllocation.MoveNext
                    Loop
                End If
                rsAllocation.Close
                .Update
                If rsStock.Fields("QcRequire") = True Then stockqcsave
            End With
            rsStock.MoveNext
       Loop
       rsPurch.Close
    End If
    rsStock.Close
    
    'StockExcise
    If UCase(cmbexciseper.text) <> "NONE" Then
        Call Excise.SaveData(gYearcode, "PR", "IC", mtype, mprefix, msrl, Trim(Str(mTouchValue)), Trim(Str(mQty)), Trim(Str(mQty2)), txtchlnnumber.text, mTempStock, IIf(cmbexciseper.text = "Product", 1, IIf(cmbexciseper.text = "Entry", 2, 0)))
    End If
    'Addon Update
    'Call addon.SaveData(gYearCode, "PR", "IC", mtype, mprefix, msrl, Trim(Str(mTouchValue)), datedoc.mDocDate)
    'Call prodaddon.SaveData(gYearCode, "PR", "IC", mtype, mprefix, msrl, Trim(Str(mTouchValue)), datedoc.mDocDate)
    
    FrmItemAddon.SaveData gYearcode, "IM", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(datedoc.mDate)
    FrmAddon.SaveData gYearcode, "IM", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(datedoc.mDate)
    
    
    'AuditTrail
    msqlstr = "insert into AuditTrail"
    msqlstr = msqlstr + " (TouchValue,Ids,EntryDate,Type,Prefix,Srl,Docdate,Amt,Branch,CompCode,Opmode,Party,OptionName,WorkStation,Authorise,AuthIds,HWSerial) Values"
    msqlstr = msqlstr + " (" + Trim(Str(mTouchValue)) + ",'" + gUser + "','" + mTouchdate + "','" + mtype + "','" + mprefix + "','" + msrl + "','" + mDate + "'," + Trim(Str(Val(txtbillamt.text))) + ",'" + gBranch + "','001','" + Entrymode + "','" + cmbparty.text + "','" + frmpurchase.Caption + "','','A00','" + gUser + "','" + gHWSerial + "')"
    
    
    CnnDatabase.CommitTrans
    'Change by Ritesh on 24-Dec-2011
    If UCase(Entrymode) = "ADD" Then
       Call lastserialupdate(gYearcode, mtype, mprefix, msrl, Trim(Str(mTouchValue)), "A00", gUser, gUser)
    End If
    
    PostSaveQuery gYearcode, gBranch, mtype, mprefix, msrl
    
    
    'Nullvalue update
    Call nullvalueupdloop("select * from purchase where Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'")
    
    'Pending Quantity Update in pickfrom table
    Dim mpickfield As String
   ' mPickFrom = "ordersstk"
    If mPickFrom = "ordersstk" Then
       mpickfield = "ordnumber"
    End If
    
    If UCase(Entrymode) = "ADD" Then
        rsStock.CursorLocation = adUseClient
        rsStock.Open "Select " + mpickfield + ",isnull(sum(qty),0) as qty from " + mTempStock + " where Branch='" + gBranch + "' And ordnumber<>'' group by " + mpickfield, CnnDatabase, adOpenStatic, adLockReadOnly
        If rsStock.EOF = False Then
            rsStock.MoveFirst
            Do Until rsStock.EOF
                msqlstr = "Update " + mPickFrom + " set Pending = Pending - " + CStr(rsStock!Qty) _
                    & " where yearcode='" + Left(rsStock.Fields(mpickfield), 11) + "'" _
                    & " And Branch='" + gBranch + "'" _
                    & " And Type='" + Mid(rsStock.Fields(mpickfield), 12, 3) + "'" _
                    & " And Prefix='" + Mid(rsStock.Fields(mpickfield), 15, 8) + "'" _
                    & " And Sno='" + Mid(rsStock.Fields(mpickfield), 23, 5) + "'" _
                    & " And Srl='" + Mid(rsStock.Fields(mpickfield), 28) + "'"
                CnnDatabase.Execute msqlstr
                rsStock.MoveNext
            Loop
        End If
        rsStock.Close
        Me.MousePointer = vbDefault
    Else
        rsStock.CursorLocation = adUseClient
        Dim rs As New ADODB.Recordset
        Dim mOA As String
                
        rs.Open "Select " + mpickfield + " as ord,isnull(sum(qty),0) as qty from " + mTempStock + " where Branch='" + gBranch + "' And ordnumber<>'' group by " + mpickfield, CnnDatabase, adOpenStatic, adLockReadOnly
        If rs.EOF <> True Then
            rs.MoveFirst
            Do While rs.EOF <> True
                mOA = mOA + "'" + rs!Ord + "',"
                rs.MoveNext
            Loop
            rs.Close
        End If
        
         If mOA <> "" Then
           mOA = Mid(mOA, 1, Len(mOA) - 1)
        End If
        
        OpenRsChange rsStock, "Stock", "Branch='" + gBranch + "' And ordnumber in (" + mOA + ") Group By Ordnumber", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
                
        If rsStock.EOF = False Then
            rsStock.MoveFirst
            Do Until rsStock.EOF
                msqlstr = "Update " + mPickFrom + " set Pending = Qty - " + CStr(rsStock!Qty) _
                    & " where Yearcode='" + Left(rsStock.Fields(1), 11) + "'" _
                    & " And Branch='" + gBranch + "'" _
                    & " And Type='" + Mid(rsStock.Fields(1), 12, 3) + "'" _
                    & " And Prefix='" + Mid(rsStock.Fields(1), 15, 8) + "'" _
                    & " And Sno='" + Mid(rsStock.Fields(1), 23, 5) + "'" _
                    & " And Srl='" + Mid(rsStock.Fields(1), 28) + "'"
                CnnDatabase.Execute msqlstr
                rsStock.MoveNext
            Loop
        End If
        rsStock.Close
        Me.MousePointer = vbDefault
    End If
    
    
    If UCase(Entrymode) = "EDIT" Then
        cmdexit_Click
    Else
        rsStock.CursorLocation = adUseClient
        rsStock.Open "delete from " + mTempStock, CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        gridprod.Rows = 1
        gridprod.Rows = 2
        gridprod.FixedRows = 1
        msrl = TxtSrl.text
        Call txtboxtextblank(frmpurchase)
        TxtLastSrl.text = msrl
        FrmAddon.BlankGrid
    
    lblmfg.Caption = FindValue("Select IsNull(sum(Qty),0) as Qty from " + mTempStock)
    lblmfg2.Caption = FindValue("Select IsNull(sum(Qty2),0) as Qty2 from " + mTempStock)
    End If
End Function

Private Function stockqcsave()
    Dim rsqc As New ADODB.Recordset
    rsqc.CursorLocation = adUseClient
    rsqc.Open "select * from stockqc where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    With rsqc
        .AddNew
        NullValueChange rsqc
        .Fields("QtySno") = 1
        .Fields("YearCode") = rsStock.Fields("YearCode")
        .Fields("Sno") = rsStock.Fields("Sno")
        .Fields("DocDate") = rsStock.Fields("DocDate")
        .Fields("Qty") = rsStock.Fields("Qty")
        .Fields("QtyType") = "A"
        .Fields("Store") = rsStock.Fields("Store")
        .Fields("SubType") = rsStock.Fields("SubType")
        .Fields("Prefix") = rsStock.Fields("Prefix")
        .Fields("Branch") = rsStock.Fields("Branch")
        .Fields("Qty2") = rsStock.Fields("Qty2")
        .Fields("Unit2") = rsStock.Fields("Unit2")
        .Fields("Reason") = rsStock.Fields("Reason")
        .Fields("Authorise") = rsStock.Fields("Authorise")
        .Fields("SelfCertified") = 0
        .Fields("Srl") = rsStock.Fields("Srl")
        .Fields("Code") = rsStock.Fields("Code")
        .Fields("MainType") = rsStock.Fields("MainType")
        .Fields("Type") = rsStock.Fields("Type")
        .Fields("Unit") = rsStock.Fields("Unit")
        .Fields("TouchValue") = rsStock.Fields("TouchValue")
        .Fields("AuthIds") = rsStock.Fields("AuthIds")
        .Fields("QCNarr") = ""
        .Fields("HWSerial") = rsStock.Fields("HWSerial")
        .Fields("WONumber") = rsStock.Fields("WONumber")
        .Fields("Factor") = rsStock.Fields("Factor")
        .Fields("FirstSno") = rsStock.Fields("FirstSno")
        .Fields("QtyEqsn") = rsStock.Fields("QtyEqsn")
        .Fields("Batch") = rsStock.Fields("Batch")
        .Fields("HWSERIAL2") = rsStock.Fields("HWSERIAL2")
        .Fields("EnteredBy") = rsStock.Fields("EnteredBy")
        rsAllocation.CursorLocation = adUseClient
        rsAllocation.Open "select name from allocations group by name", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsAllocation.EOF = False Then
           rsAllocation.MoveFirst
           Do Until rsAllocation.EOF
              .Fields("X" + rsAllocation.Fields("name")) = rsStock.Fields("X" + rsAllocation.Fields("name"))
              rsAllocation.MoveNext
           Loop
        End If
        rsAllocation.Close
        .Update
    End With
    rsqc.Close
End Function

Private Function repeatrecord(xsno As String)
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from " + mTempStock + " where sno='" + xsno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        rsPurch.CursorLocation = adUseClient
        rsPurch.Open "select * from " + mTempStock + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        mSno = Trim(Str(Val(FindValue("select max(sno) as sno from " + mTempStock + ""))))
        mSno = FindSno(mSno)
        For i = 1 To Val(txtrecord.text)
            With rsPurch
                .AddNew
                NullValueChange rsPurch
                .Fields("yearcode") = rsStock.Fields("yearcode")
                .Fields("yearcode") = rsStock.Fields("yearcode")
                .Fields("subtype") = rsStock.Fields("subtype")
                .Fields("type") = rsStock.Fields("type")
                .Fields("prefix") = rsStock.Fields("prefix")
                .Fields("srl") = rsStock.Fields("srl")
                .Fields("branch") = rsStock.Fields("branch")
                .Fields("sno") = mSno
                .Fields("code") = rsStock.Fields("code")
                .Fields("QCRequire") = rsStock.Fields("QCRequire")
                
                .Fields("currname") = rsStock.Fields("currname")
                .Fields("currrate") = rsStock.Fields("currrate")
                .Fields("docdate") = rsStock.Fields("docdate")
                .Fields("qty") = rsStock.Fields("qty")
                .Fields("qty2") = rsStock.Fields("qty2")
                .Fields("unit") = rsStock.Fields("unit")
                .Fields("perunit") = rsStock.Fields("perunit")
                .Fields("rate") = rsStock.Fields("rate")
                .Fields("disc") = rsStock.Fields("disc")
                .Fields("discamt") = rsStock.Fields("discamt")
                .Fields("amt") = rsStock.Fields("amt")
                .Fields("unitrate") = rsStock.Fields("unitrate")
                
                .Fields("store") = rsStock.Fields("store")
                .Fields("ordnumber") = rsStock.Fields("ordnumber")
                .Fields("narr") = rsStock.Fields("narr")
                .Fields("notinstock") = rsStock.Fields("notinstock")
                .Fields("branch") = rsStock.Fields("branch")
                .Fields("zqty") = rsStock.Fields("zqty")
                .Fields("chlnnumber") = rsStock.Fields("chlnnumber")
                .Fields("rateper") = rsStock.Fields("rateper")
                .Fields("batch") = rsStock.Fields("batch")
                .Fields("mfgdate") = rsStock.Fields("mfgdate")
                .Fields("mrp") = rsStock.Fields("mrp")
                .Fields("expdate") = rsStock.Fields("expdate")
                .Fields("chlndate") = rsStock.Fields("chlndate")
                .Fields("exciseas") = rsStock.Fields("exciseas")
                .Fields("taxable") = rsStock.Fields("taxable")
                .Fields("acceptedqty") = rsStock.Fields("acceptedqty")
                .Fields("pending") = rsStock.Fields("pending")
                .Fields("qty2") = rsStock.Fields("qty2")
                .Fields("unit2") = rsStock.Fields("unit2")
                .Fields("invoiceqty") = rsStock.Fields("invoiceqty")
                .Fields("authorise") = rsStock.Fields("authorise")
                .Fields("authids") = rsStock.Fields("authids")
                .Fields("prodate") = rsStock.Fields("prodate")
                .Fields("HWSerial") = rsStock.Fields("HWSerial")
                .Fields("HWSerial2") = rsStock.Fields("HWSerial2")
                .Fields("cancelled") = rsStock.Fields("cancelled")
                .Fields("firstsno") = 0
                For x = 0 To gridallocation.Rows - 1
                    .Fields("X" + gridallocation.TextMatrix(x, 0)) = rsStock.Fields("X" + gridallocation.TextMatrix(x, 0))
                Next
                .Update
                'Call prodaddon.blankrecordadd("@D", "PR", "IC", mtype, mprefix, msrl, mSno, rsstock.Fields("code"))
                FrmItemAddon.CopyRecordOfSno xsno, mSno
                mSno = FindSno(mSno)
            End With
        Next
        rsPurch.Close
    End If
    rsStock.Close
    sptotamtcalc
    cmbtaxname_click
    billamtcalc
    Call griddataentrysetting("DATEENTRY - INWARD CHALLAN", msqlstr, gridprod)
End Function

Private Sub txtsrl_Change()
    'txtsrl.text = ""
End Sub

Private Function doctypedefaultvar()
    Dim rstrtype As New ADODB.Recordset
    rstrtype.CursorLocation = adUseClient
    rstrtype.Open "select * from doctypes where code='" + mtype + "' and branch='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rstrtype.EOF = False Then
        cmbexciseper.ListIndex = rstrtype.Fields("exciseas")
        mAuthoReq = rstrtype.Fields("AuthReq")
        mStore = FindValue("select name from stores where code='" & Trim(rstrtype!DefaultStore) & "' and branch='" + gBranch + "'")
    End If
    rstrtype.Close
End Function

Private Function AllocationValue() As String
    AllocationValue = ""
    If gridallocation.Rows = 0 Then Exit Function
    For i = 0 To gridallocation.Rows - 1
        AllocationValue = AllocationValue + gridallocation.TextMatrix(i, 0) + "~" + gridallocation.TextMatrix(i, 1) + "^"
    Next
    
End Function

Private Sub txttax_LostFocus()
    billamtcalc
End Sub

Private Sub txttaxable_LostFocus()
    billamtcalc
End Sub
Private Sub DeleteTransaction()
    Dim mDeleans As Integer
    mDeleans = MsgBox("Are you sure to Delete", vbYesNo)
    
    If mDeleans = vbYes Then
        Dim msqlstr
        msqlstr = "(Select Stock.OrdNumber,Sum(Qty) as Qty From Stock Where "
        msqlstr = msqlstr + " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "' Group By OrdNumber)"
        Dim mRs As New ADODB.Recordset
        mRs.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
        mRs.MoveFirst
        Do While mRs.EOF <> True
        Dim mQty As String
            mQty = Val(mRs!Qty)
            CnnDatabase.Execute "Update Ordersstk set Pending = Pending+" & Val(mQty) & "  Where Branch = '" + gBranch + "' And SubType ='OP' and YearCode+Type+Prefix+Sno+Srl =  '" + mRs!OrdNumber + "'"
            mRs.MoveNext
        Loop
        mRs.Close
        
        'Advance lic
'        rsStock.Open "Select StockSerial,isnull(Sum(Qty),0) as Qty,isnull(Sum(Amt/CurrRate),0) as USD,isnull(Sum(Amt/Currrate),0) as AmtINR From Stock Where Branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "' and StockSerial<>''  And StockSerial<> 'Duty Drawback' Group By StockSerial", CnnDatabase, adOpenKeyset, adLockReadOnly
'        If rsStock.EOF <> True Then
'            Do While rsStock.EOF <> True
'                Dim mLicQty As String, mLicImpQty As String, mLicOD As String, mQtyImp As String
'                mLicQty = FindValue("Select Sum(Qty) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                mLicOD = FindValue("Select OD From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                mQtyImp = FindValue("Select Sum(QtyImp) From AdvanceLic Where LicNo='" + rsStock!StockSerial + "'")
'                If mLicQty <> "" Then
'                    If Val(mLicOD) >= 42 Then
'                        mLicImpQty = Round(mLicQty * 135 / 100, 2)
'                    Else
'                        mLicImpQty = Round(mLicQty * 118 / 100, 2)
'                    End If
'                End If
'                CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp - '" & Val(rsStock!Qty) & "',AmtImpINR =AmtImpINR + '" & Val(rsStock!AmtInr) & "',AmtImpUSD =AmtImpUSD + '" & Val(rsStock!USD) & "' Where LicNo ='" + rsStock!StockSerial + "'"
'                rsStock.MoveNext
'            Loop
'        End If
'        rsStock.Close
'
            
        DeleteData "Stock", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "AddonIC", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "StockQc", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "'  and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "Addon@D", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "StockExcise", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "Ledger", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "Purchase", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "OutStanding", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
    End If
    cmdexit_Click
End Sub

Private Sub PrintTransaction()
    printdoc.getdesigndata gSubtype
    printdoc.Top = (frmpurchase.Height - printdoc.Height) / 2
    printdoc.Left = (frmpurchase.Width - printdoc.Width) / 2
    printdoc.Visible = True
End Sub
Private Function PrintVoucher(xyearcode As String, xtype As String, xprefix As String, xsrl As String, xdesignname As String)
    mtable = "Purchase"
    mTableStk = "Stock"
    'serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    'multiplepage = False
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
        msqlstr = msqlstr + " inner join master on master.code=stock.Party"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonIC  on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " inner join Address on Address.code=Purchase.Code And Address.Sno=Purchase.AltAddress"
        msqlstr = msqlstr + " where stock.Branch='" + gBranch + "' and  stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' And Stock.Qty>0 order by stock.sno"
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
        msqlstr = msqlstr + " left outer join AddonIC on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " inner join master on master.code=stock.Party"
        msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " inner join Address on Address.code=Purchase.Code And Address.Sno=Purchase.AltAddress"
        
        msqlstr = msqlstr + " where stock.Branch='" + gBranch + "' and stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    'Body Part Print
    Dim rsData As New ADODB.Recordset
    Dim rsdata1 As New ADODB.Recordset
    Dim mTop As Integer
    mbodylinetop = 0
    mTop = 0
    mxTop = 0
    mTopBody = 0
    rsData.CursorLocation = adUseClient
    If gCompany = "SURAJ" Then
        rsData.Open "select * from stock where stock.Branch='" + gBranch + "' and yearcode='" + xyearcode + "' and  type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "' order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "select * from stock where stock.Branch='" + gBranch + "' and yearcode='" + xyearcode + "' and  type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "' And Stock.Qty>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mTop = 0
        Do Until rsData.EOF
            msqlstr = " from stock"
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
            msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
            msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
            msqlstr = msqlstr + " inner join master on master.code=stock.Party "
            msqlstr = msqlstr + " inner join Address on Address.code=Purchase.Code And Address.Sno=Purchase.AltAddress"
            msqlstr = msqlstr + " where stock.Branch='" + gBranch + "' and  stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "'  order by stock.sno"
            
            'If (mtop + mBodyTop) >= mBodyBottom Then
            If (mTop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                'rsDocDesign1.Close
                mTop = 0
                PageBreak xdesignname, xyearcode, xtype, xprefix, xsrl
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from stock"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
                msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode='" + rsData.Fields("YearCode") + "' And[addon@d].type='" + rsData.Fields("Type") + "' And [addon@d].prefix='" + rsData.Fields("Prefix") + "' And [addon@d].Srl='" + rsData.Fields("Srl") + "' And [addon@d].sno='" + rsData.Fields("Sno") + "'"
                msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl "
                msqlstr = msqlstr + " inner join master on master.code=stock.Party "
                msqlstr = msqlstr + " inner join Address on Address.code=Purchase.Code And Address.Sno=Purchase.AltAddress"
                msqlstr = msqlstr + " where stock.Branch='" + gBranch + "' and  stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "' order by stock.sno"
                'transferintextfile msqlstr
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mTop, mTopMargin, mLeftMargin)
            Else
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mTop, mTopMargin, mLeftMargin)
            End If
            If blanktext = False Then mTop = mTop + mTopBody
            'Base1 Print
            rsData.MoveNext
            If mxTop <> 0 Then
                If mTop < mxTop Then
                    mTop = mxTop
                Else
                    mxTop = mTop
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
        msqlstr = msqlstr + " inner join master on master.code=stock.Party"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonIC on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " inner join Address on Address.code=Purchase.Code And Address.Sno=Purchase.AltAddress"
        msqlstr = msqlstr + " where stock.Branch='" + gBranch + "' and  stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    'multiplepage = False
    lastpage = False
    pageno = 0
End Function


Private Function PageBreak(xdesignname As String, xyearcode As String, xtype As String, xprefix As String, xsrl As String)
    'multiplepage = True
    lastpage = False
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonIC on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and  AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " left outer join Addon@D on Addon@D.yearcode=stock.yearcode and Addon@D.type=stock.type and Addon@D.prefix=stock.prefix and Addon@D.Sno=Stock.Sno and Addon@D.srl=stock.srl"
        msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " inner join master on master.code=Purchase.code"
        msqlstr = msqlstr + " inner join Address on Address.code=Purchase.code and Address.Sno=Purchase.AltAddress"
        msqlstr = msqlstr + " where stock.Branch='" + gBranch + "' and stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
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
        msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " inner join master on master.code=stock.Party"
        msqlstr = msqlstr + " left outer join AddonIC on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " left outer join Addon@D on Addon@D.yearcode=stock.yearcode and Addon@D.type=stock.type and Addon@D.prefix=stock.prefix and Addon@D.Sno=Stock.Sno and Addon@D.srl=stock.srl"
        msqlstr = msqlstr + " inner join Address on Address.code=Purchase.code and Address.Sno=Purchase.AltAddress"
        msqlstr = msqlstr + " where stock.Branch='" + gBranch + "' and stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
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
        msqlstr = msqlstr + " left outer join AddonIC on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " inner join master on master.code=stock.Party"
        msqlstr = msqlstr + " left outer join Addon@D on Addon@D.yearcode=stock.yearcode and Addon@D.type=stock.type and Addon@D.prefix=stock.prefix and Addon@D.Sno=Stock.Sno and Addon@D.srl=stock.srl"
        msqlstr = msqlstr + " inner join Address on Address.code=Purchase.code and Address.Sno=Purchase.AltAddress"
        msqlstr = msqlstr + " where stock.Branch='" + gBranch + "' and stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Function

Public Function PostSaveQuery(mYearCode As String, mBranch As String, mtype As String, mprefix As String, msrl As String)
    Dim mQuery As String
    mQuery = UCase(Trim(FindValue("Select IsNull(PostSave,'') from Doctypes where Code='" + mtype + "' and Branch='" + mBranch + "'")))
    'update stock set store='100035' where branch='~BrancH' and type='~Type' and Prefix='~Prefix' and srl='~Srl'
    If mQuery = "" Then Exit Function
    Dim mStr As String, i As Integer
    mQuery = Replace(mQuery, "~BRANCH", mBranch)
    mQuery = Replace(mQuery, "~YEARCODE", mYearCode)
    mQuery = Replace(mQuery, "~TYPE", mtype)
    mQuery = Replace(mQuery, "~PREFIX", mprefix)
    mQuery = Replace(mQuery, "~SRL", msrl)
        
    On Error GoTo mError
    Do While mQuery <> ""
        If InStr(mQuery, "^") <> 0 Then
            mStr = Mid(mQuery, 1, InStr(mQuery, "^") - 1)
            mQuery = Mid(mQuery, InStr(mQuery, "^") + 1, Len(mQuery))
        Else
            mStr = Mid(mQuery, 1, Len(mQuery))
            mQuery = ""
        End If
        If mStr <> "" Then CnnDatabase.Execute mStr
    Loop
    
mError:

End Function

Public Sub FetchChargesinGrid(Grid As MSHFlexGrid, mtype As String)
'Fld,Head,EqAmt as [.],ExTax as [..],'' as Amt,'' as Value,Equation,Code
    With Grid
        .FixedCols = 0
        .Cols = 8
        Dim rsChg As New ADODB.Recordset, mFind As Boolean
        OpenRsView rsChg, "Charges", "DocType='" + mtype + "' And Branch='" + gBranch + "'", "Fld,Head,EqAmt as [ ],EqTax as [..],'' as Amt,'' as Value,Equation,Code", , "Fld"
        If rsChg.EOF = False Then
            Set .DataSource = rsChg
        Else
            mFind = True
        End If
        If .Rows = 1 Then .Rows = 2
        .FixedRows = 1
        If .Cols > 1 Then .FixedCols = 2
        
        .ColWidth(0) = 0
        .ColWidth(1) = 2000
        .ColWidth(2) = 300
        .ColWidth(3) = 0
        .ColWidth(4) = 1500
        .ColWidth(5) = 1200
        .ColWidth(6) = 0
        .ColWidth(7) = 0
        
        .ColAlignment(2) = 7
        .ColAlignment(3) = 7
        
        If FindData("Charges", "DocType", "DocType='" + mtype + "' And Branch='" + gBranch + "' and Ltrim(Rtrim(EqAmt))<>'' and Ltrim(Rtrim(Code))=''") = mtype Then mFind = True
        Dim atype As String
'        atype = ReadFile(App.Path + "\TfatDNCN.inf")
'        If mFind = True And gSubtype <> "RP" And gSubtype <> "IA" And InStr(1, atype, gType) = 0 Then
'            MsgBox gSal + " Charges posting not found proper", vbOKOnly + vbInformation
'            Grid.Tag = "S"
'        End If
    End With
End Sub

Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mdatabase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal msqlstr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(msqlstr) <> "", msqlstr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mdatabase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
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
            ElseIf xdatabase.Fields(i).Type = 3 Then  'int
            On Error Resume Next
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
        
    Next
End Function

Private Sub txtValue_LostFocus()
billamtcalc
End Sub
