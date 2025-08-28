VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmYeild 
   Appearance      =   0  'Flat
   BackColor       =   &H00ADB6D6&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Dispatch Authorisation"
   ClientHeight    =   8535
   ClientLeft      =   3075
   ClientTop       =   2445
   ClientWidth     =   12945
   BeginProperty Font 
      Name            =   "Tahoma"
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
   ScaleHeight     =   8535
   ScaleWidth      =   12945
   Visible         =   0   'False
   Begin MSComCtl2.DTPicker FromDate 
      Height          =   375
      Left            =   7560
      TabIndex        =   92
      Top             =   120
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   154271745
      CurrentDate     =   44047
   End
   Begin SSLProd.printdoc printdoc 
      Height          =   4005
      Left            =   3600
      TabIndex        =   65
      Top             =   2280
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   7064
   End
   Begin VB.TextBox txtRLFIPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   7080
      Locked          =   -1  'True
      TabIndex        =   88
      Top             =   7320
      Width           =   735
   End
   Begin VB.TextBox txtRLFFPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   7080
      Locked          =   -1  'True
      TabIndex        =   87
      Top             =   6840
      Width           =   735
   End
   Begin VB.TextBox txtPrimeIPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   3240
      Locked          =   -1  'True
      TabIndex        =   84
      Top             =   7320
      Width           =   735
   End
   Begin VB.TextBox txtPrimeFPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   3240
      Locked          =   -1  'True
      TabIndex        =   83
      Top             =   6840
      Width           =   735
   End
   Begin VB.TextBox txtRLFinal 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   80
      Top             =   3720
      Width           =   975
   End
   Begin VB.TextBox txtPrime 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   78
      Top             =   2280
      Width           =   975
   End
   Begin VB.TextBox txtPeelingScrap 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   75
      Top             =   5400
      Width           =   975
   End
   Begin VB.TextBox TxtIssuePeelingScrapPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   8640
      Locked          =   -1  'True
      TabIndex        =   71
      Top             =   5760
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.TextBox TxtPeelingScrapPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   8640
      Locked          =   -1  'True
      TabIndex        =   70
      Top             =   5280
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.TextBox TxtTotal4 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   9720
      Locked          =   -1  'True
      TabIndex        =   63
      Top             =   6000
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtIssueBLPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   12000
      Locked          =   -1  'True
      TabIndex        =   62
      Top             =   7320
      Width           =   735
   End
   Begin VB.TextBox TxtIssueScrapPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   10440
      Locked          =   -1  'True
      TabIndex        =   60
      Top             =   7320
      Width           =   735
   End
   Begin VB.TextBox TxtIssueRejectPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   8880
      Locked          =   -1  'True
      TabIndex        =   58
      Top             =   7320
      Width           =   735
   End
   Begin VB.TextBox TxtIssueRLPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   5160
      Locked          =   -1  'True
      TabIndex        =   56
      Top             =   7320
      Width           =   855
   End
   Begin VB.TextBox TxtIssueFper 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   54
      Top             =   7320
      Width           =   855
   End
   Begin VB.TextBox txtFk2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2640
      Locked          =   -1  'True
      TabIndex        =   51
      Top             =   1800
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txtWonumber 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   1920
      TabIndex        =   50
      Top             =   240
      Width           =   3735
   End
   Begin VB.TextBox TxtOrderFP 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   6720
      TabIndex        =   46
      Top             =   1080
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker DTPCompeleteDate 
      Height          =   375
      Left            =   2280
      TabIndex        =   45
      Top             =   1080
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   16777152
      CalendarTitleBackColor=   16777152
      CalendarTrailingForeColor=   16777152
      Format          =   154271745
      CurrentDate     =   41157
   End
   Begin VB.TextBox txtBlPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   12000
      Locked          =   -1  'True
      TabIndex        =   44
      Top             =   6840
      Width           =   735
   End
   Begin VB.TextBox TxtScrapper 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   10440
      Locked          =   -1  'True
      TabIndex        =   42
      Top             =   6840
      Width           =   750
   End
   Begin VB.TextBox TxtrejectionPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   8880
      Locked          =   -1  'True
      TabIndex        =   40
      Top             =   6840
      Width           =   735
   End
   Begin VB.TextBox TxtRLPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   5160
      Locked          =   -1  'True
      TabIndex        =   38
      Top             =   6840
      Width           =   855
   End
   Begin VB.TextBox TxtFinishYield 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   36
      Top             =   6840
      Width           =   855
   End
   Begin VB.TextBox TxtTotal3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   7080
      Locked          =   -1  'True
      TabIndex        =   34
      Top             =   6000
      Width           =   1215
   End
   Begin VB.TextBox TxtP3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   9720
      Locked          =   -1  'True
      TabIndex        =   33
      Top             =   2280
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtP2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   8400
      Locked          =   -1  'True
      TabIndex        =   32
      Top             =   2280
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtP1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   7080
      Locked          =   -1  'True
      TabIndex        =   31
      Top             =   2280
      Width           =   1215
   End
   Begin VB.TextBox TxtRmk3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   9720
      Locked          =   -1  'True
      TabIndex        =   30
      Top             =   1800
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtRmk2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   8400
      Locked          =   -1  'True
      TabIndex        =   29
      Top             =   1800
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtRm 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   7080
      Locked          =   -1  'True
      TabIndex        =   28
      Top             =   1800
      Width           =   1215
   End
   Begin VB.TextBox TxtTotal2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   5040
      Locked          =   -1  'True
      TabIndex        =   24
      Top             =   6000
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtTotal1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   23
      Top             =   6000
      Width           =   975
   End
   Begin VB.TextBox TxtBl3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   5040
      Locked          =   -1  'True
      TabIndex        =   22
      Top             =   4680
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtBl2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   21
      Top             =   4680
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtBL1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   20
      Top             =   4680
      Width           =   975
   End
   Begin VB.TextBox TxtScrap3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   5040
      Locked          =   -1  'True
      TabIndex        =   19
      Top             =   4200
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtScrap2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   18
      Top             =   4200
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtScrap1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   17
      Top             =   4200
      Width           =   975
   End
   Begin VB.TextBox TxtReject3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   5040
      Locked          =   -1  'True
      TabIndex        =   16
      Top             =   2760
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtReject2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   15
      Top             =   2760
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtReject1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   14
      Top             =   2760
      Width           =   975
   End
   Begin VB.TextBox TxtRl3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   5040
      Locked          =   -1  'True
      TabIndex        =   13
      Top             =   3240
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtRl2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   12
      Top             =   3240
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtRl1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   11
      Top             =   3240
      Width           =   975
   End
   Begin VB.TextBox TxtFk3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   5040
      Locked          =   -1  'True
      TabIndex        =   10
      Top             =   1800
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtFK1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   1800
      Width           =   975
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   9600
      TabIndex        =   47
      Top             =   7995
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmYeild.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2951538
   End
   Begin XButtons.XButton cmdcancel 
      Height          =   465
      Left            =   11760
      TabIndex        =   48
      Top             =   7995
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmYeild.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2951538
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   405
      Left            =   240
      TabIndex        =   49
      Tag             =   "PROD"
      Top             =   240
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   714
      ForeColor       =   0
      Caption         =   "&Pick Lot No"
      Picture         =   "FrmYeild.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2951538
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   10680
      TabIndex        =   52
      Top             =   7995
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmYeild.frx":0E86
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2951538
   End
   Begin XButtons.XButton CmdYPrint 
      Height          =   405
      Left            =   9480
      TabIndex        =   64
      Tag             =   "PROD"
      Top             =   240
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   714
      ForeColor       =   0
      Caption         =   "&Second Print"
      Picture         =   "FrmYeild.frx":13E0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2951538
   End
   Begin VB.CommandButton CmdFinishAuth 
      Caption         =   "Authorise"
      Height          =   375
      Left            =   3600
      TabIndex        =   66
      Top             =   1800
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton OPTRLAuthorise 
      Caption         =   "Authorise"
      Height          =   375
      Left            =   3600
      TabIndex        =   67
      Top             =   3240
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton OptRejAuth 
      Caption         =   "Authorise"
      Height          =   375
      Left            =   3600
      TabIndex        =   68
      Top             =   2760
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton OptScrapAuth 
      Caption         =   "Authorise"
      Height          =   375
      Left            =   3600
      TabIndex        =   69
      Top             =   4200
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton OptPeelingScrap 
      Caption         =   "Authorise"
      Height          =   375
      Left            =   3600
      TabIndex        =   76
      Top             =   5400
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton CmdPrimeAuth 
      Caption         =   "Authorise"
      Height          =   375
      Left            =   3600
      TabIndex        =   89
      Top             =   2280
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton CmdRLFinalAuth 
      Caption         =   "Authorise"
      Height          =   375
      Left            =   3600
      TabIndex        =   90
      Top             =   3720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker ToDate 
      Height          =   375
      Left            =   7560
      TabIndex        =   93
      Top             =   600
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   154271745
      CurrentDate     =   44047
   End
   Begin VB.Label Label33 
      BackStyle       =   0  'Transparent
      Caption         =   "To Date"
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
      Left            =   6360
      TabIndex        =   94
      Top             =   600
      Width           =   975
   End
   Begin VB.Label Label32 
      BackStyle       =   0  'Transparent
      Caption         =   "From Date"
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
      Left            =   6360
      TabIndex        =   91
      Top             =   120
      Width           =   975
   End
   Begin VB.Label Label31 
      BackStyle       =   0  'Transparent
      Caption         =   "RL(Final)%"
      Height          =   375
      Left            =   6120
      TabIndex        =   86
      Top             =   7320
      Width           =   1095
   End
   Begin VB.Label Label30 
      BackStyle       =   0  'Transparent
      Caption         =   "RL(Final)%"
      Height          =   375
      Left            =   6120
      TabIndex        =   85
      Top             =   6840
      Width           =   1095
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "Prime %"
      Height          =   255
      Left            =   2400
      TabIndex        =   82
      Top             =   7320
      Width           =   735
   End
   Begin VB.Label Label28 
      BackStyle       =   0  'Transparent
      Caption         =   "Prime %"
      Height          =   255
      Left            =   2400
      TabIndex        =   81
      Top             =   6840
      Width           =   735
   End
   Begin VB.Label Label27 
      BackStyle       =   0  'Transparent
      Caption         =   "RL (Final)"
      Height          =   375
      Left            =   120
      TabIndex        =   79
      Top             =   3720
      Width           =   1455
   End
   Begin VB.Label Label26 
      BackStyle       =   0  'Transparent
      Caption         =   "Prime Excess"
      Height          =   375
      Left            =   120
      TabIndex        =   77
      Top             =   2280
      Width           =   1455
   End
   Begin VB.Label Label25 
      BackStyle       =   0  'Transparent
      Caption         =   "Peeling Scrap"
      Height          =   255
      Left            =   120
      TabIndex        =   74
      Top             =   5400
      Width           =   1215
   End
   Begin VB.Label Label24 
      BackStyle       =   0  'Transparent
      Caption         =   "Peeling Scrap%"
      Height          =   495
      Left            =   7800
      TabIndex        =   73
      Top             =   5760
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label Label23 
      BackStyle       =   0  'Transparent
      Caption         =   "Peeling Scrap%"
      Height          =   495
      Left            =   7800
      TabIndex        =   72
      Top             =   5280
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label Label22 
      BackStyle       =   0  'Transparent
      Caption         =   "B.L.%"
      Height          =   255
      Left            =   11280
      TabIndex        =   61
      Top             =   7320
      Width           =   735
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap %"
      Height          =   255
      Left            =   9720
      TabIndex        =   59
      Top             =   7320
      Width           =   735
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Reject %"
      Height          =   255
      Left            =   8040
      TabIndex        =   57
      Top             =   7320
      Width           =   855
   End
   Begin VB.Label Label19 
      BackStyle       =   0  'Transparent
      Caption         =   "RL(Inter)%"
      Height          =   255
      Left            =   4080
      TabIndex        =   55
      Top             =   7320
      Width           =   1095
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Issue Yield %"
      Height          =   255
      Left            =   120
      TabIndex        =   53
      Top             =   7320
      Width           =   1215
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "B.L. %"
      Height          =   375
      Left            =   11280
      TabIndex        =   43
      Top             =   6840
      Width           =   615
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap %"
      Height          =   375
      Left            =   9720
      TabIndex        =   41
      Top             =   6840
      Width           =   975
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Reject %"
      Height          =   375
      Left            =   8040
      TabIndex        =   39
      Top             =   6840
      Width           =   975
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "RL(Inter)%"
      Height          =   375
      Left            =   4080
      TabIndex        =   37
      Top             =   6840
      Width           =   1095
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Finish Yield %"
      Height          =   255
      Left            =   120
      TabIndex        =   35
      Top             =   6840
      Width           =   1215
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Total"
      Height          =   375
      Left            =   6360
      TabIndex        =   27
      Top             =   6000
      Width           =   615
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Pilger"
      Height          =   375
      Left            =   6360
      TabIndex        =   26
      Top             =   2280
      Width           =   615
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "RM Kg"
      Height          =   375
      Left            =   6360
      TabIndex        =   25
      Top             =   1800
      Width           =   615
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Total"
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   6000
      Width           =   975
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "B.L."
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   4680
      Width           =   975
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap"
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   4200
      Width           =   1215
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Reject"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "RL (Inter)"
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   3240
      Width           =   1455
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Finish Kg"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "RM TO Finish Yield"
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
      Left            =   9360
      TabIndex        =   2
      Top             =   1080
      Width           =   2055
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Order Full / Part "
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
      Left            =   4800
      TabIndex        =   1
      Top             =   1080
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Order Complete Dt."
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
      Left            =   240
      TabIndex        =   0
      Top             =   1080
      Width           =   2055
   End
   Begin VB.Shape Shape1 
      BackStyle       =   1  'Opaque
      Height          =   615
      Left            =   -120
      Top             =   7920
      Width           =   13215
   End
End
Attribute VB_Name = "FrmYeild"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public mStore As String
Private Sub cmdaccept_Click()
    txtWonumber.text = ""
    cmdSave.Enabled = True
    With frmpickdata
            Dim mRit As New ADODB.Recordset, mWoNo As String
            'If mWoNo <> "" Then
            '     mWoNo = Mid(mWoNo, 1, Len(mWoNo) - 1)
            'End If
            
            'If mWoNo <> "" Then
            
        If gBranch = "HO" Then
            .mRepStr = " from workorder as a" & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " Where A.Branch='" + gBranch + "' And A.Docdate between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "'  and '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' and A.yearcode+A.Type+A.Prefix+A.Srl in (Select Distinct WoNumber From Stock S Where Branch='" + gBranch + "' ANd Store in ('100085','100069','100027','100047','100136','100160','100179') And WoNumber<>'' And Yearcode > '00101042023') And  a.Pending<>0 And Right(A.Type,1) = 'L'" & _
                    " order by a.docdate,a.type,a.srl"
        Else
            .mRepStr = " from workorder as a" & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " Where A.Branch='" + gBranch + "' And A.Docdate between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "'  and '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' and A.yearcode+A.Type+A.Prefix+A.Srl in (Select Distinct WoNumber From Stock S Where Branch='" + gBranch + "' ANd Store in ('100005') And WoNumber<>'' And Yearcode > '00101042012') And  a.Pending<>0 And Right(A.Type,1) = 'L'" & _
                    " order by a.docdate,a.type,a.srl"
        End If
            'Else
            '    MsgBox "Data not found", vbCritical
            '    Exit Sub
            'End If
                .mRepCode = "PICKDATA - WORKORDER"
                .LblHeading.Caption = "Pick from Work Order"
                .Tag = "WorkOrder"
                .mMultiSelect = True
                .Show vbModal
                txtWonumber.text = .Tag
                
                If .Tag <> "" Then
                    Dim mTotalLot As String
                    'mTotalLot = FindValue("Select Isnull(F006,'') From AddonWo Where YearCode+Type+Prefix+Srl = '" + txtWonumber.text + "'")
                    
                    '100005 chnd dispatch
                    ''100085','100069','100027','100047','100136','100064','100160'
                    'MPD - Dispatch , SPD - Dispatch ,PTD - Dispatch ,STD - Dispatch ,IPD - Dispatch ,FFD Dispatch
                    If gBranch = "HO" Then
                        mStore = FindValue("Select Top 1 isnull(Store,'') From Stock Where Branch='" + gBranch + "' ANd WoNumber in (" + txtWonumber.text + ") And Store in ('100085','100069','100027','100047','100136','100160','100179') And Qty >0")
                    Else
                        mStore = FindValue("Select Top 1 isnull(Store,'') From Stock Where Branch='" + gBranch + "' ANd WoNumber in (" + txtWonumber.text + ") And Store in ('100005') And Qty >0")
                    End If
                    mRit.CursorLocation = adUseClient
                    If gBranch = "HO" Then
                    mRit.Open "Select Distinct WoNumber From Stock Where Branch='" + gBranch + "' ANd  WoNumber in (" + txtWonumber.text + ") And Store in ('100085','100069','100027','100047','100136','100160','100179')", CnnDatabase, adOpenDynamic, adLockReadOnly
                    Else
                    mRit.Open "Select Distinct WoNumber From Stock Where Branch='" + gBranch + "' ANd  WoNumber in (" + txtWonumber.text + ") And Store in ('100005')", CnnDatabase, adOpenDynamic, adLockReadOnly
                    End If
                    Dim mPlanning As String
                    If mRit.EOF <> True Then
                        Dim i As Integer
                        For i = 0 To mRit.RecordCount - 1
                          If gBranch = "HO" Then
                            If FindValue("Select Isnull(Sum(Qty),0) From Stock Where Branch='" + gBranch + "' ANd WoNumber = '" + mRit.Fields(0) + "'  And Store in ('100085','100069','100027','100047','100136','100160','100179') And Qty >0 And Code not like 'Scrap%' And Wasteflag=''") = 0 Then
                                mPlanning = "False"
                                MsgBox "Finish Qty not found in planning Copy number " + mRit!WoNumber + ""
                                Exit For
                            Else
                                mPlanning = "True"
                            End If
                          Else
                            If FindValue("Select Isnull(Sum(Qty),0) From Stock Where Branch='" + gBranch + "' ANd WoNumber = '" + mRit.Fields(0) + "'  And Store in ('100005') And Qty >0 And Code not like 'Scrap%' And Wasteflag=''") = 0 Then
                                mPlanning = "False"
                                MsgBox "Finish Qty not found in planning Copy number " + mRit!WoNumber + ""
                                Exit For
                            Else
                                mPlanning = "True"
                            End If
                          End If
                            mRit.MoveNext
                        Next
                    End If
                    mRit.Close
                    
                    If mPlanning = "False" Then
                        cmdSave.Enabled = False
                        Exit Sub
                    Else
                        cmdSave.Enabled = True
                    End If
                    TxtRm.text = FindValue("Select Isnull(Sum(Qty),0) From WorkOrderstk Where Branch='" + gBranch + "' ANd YearCode+Type+Prefix+Srl in  (" + txtWonumber.text + ")")
                    'Added by ritesh as per suraj reuirement on date 19th sep 2013
                    TxtRmk2.Visible = True
                    TxtRmk2.text = FindValue("Select Isnull(Sum(Qty2),0) From WorkOrderstk Where Branch='" + gBranch + "' ANd YearCode+Type+Prefix+Srl in  (" + txtWonumber.text + ")")
                    CmdFinishAuth.Visible = True
                    OptRejAuth.Visible = True
                    OPTRLAuthorise.Visible = True
                    OptScrapAuth.Visible = True
                    OptPeelingScrap.Visible = True
                    CmdPrimeAuth.Visible = True
                    CmdRLFinalAuth.Visible = True
                    Dim mRecordSet As New ADODB.Recordset
                    Dim msqlstr As String
                    
                    '''prime '100167','100170'
                    '''& " SUM(Case When WasteFlag = 'R' And Subtype='MP' And Store in ('100168','100171') Then Stock.Qty Else 0 End) as RL
                    
                    If gBranch = "SLCHND" Then
                    msqlstr = "Select sum(Case When Store in ('100005') And Code not like 'Scrap%' And Wasteflag='' Then Stock.Qty Else 0 End) as Fk1," _
                            & " SUM(Case When WasteFlag = 'R' And Subtype='MP' And Store in ('100006') Then Stock.Qty Else 0 End) as RL," _
                            & " SUM(Case When WasteFlag = 'R' And Subtype='MP' And Store in ('100007') Then Stock.Qty Else 0 End) as RLFinal," _
                            & " SUM(Case When Store in ('100010') and  Subtype='MP' Then Stock.Qty Else 0 End) as Prime," _
                            & " SUM(Case When Store in ('100005') And Code not like 'Scrap%' And Wasteflag='' Then Stock.Qty2 Else 0 End) as Fk2," _
                            & " SUM(Case When WasteFlag = 'W' And Code = 'SCRAP' And Subtype='MP'  Then Stock.Qty Else 0 End) as Scrap," _
                            & " SUM(Case When WasteFlag = 'W' And Code = 'PEELING SCRAP' And Subtype='MP' Then Stock.Qty Else 0 End) as PeelingScrap," _
                            & " SUM(Case When WasteFlag = 'W' And Code not Like '%SCRAP%' And Code not Like 'WASTE%' And Subtype='MP' Then Stock.Qty Else 0 End) as Reject," _
                            & " SUM( Case When WasteFlag = 'L' And Subtype='MP' Then Stock.Qty Else 0 End) as BL1 From Stock " _
                            & " Where Branch='" + gBranch + "' ANd Wonumber in (" + txtWonumber.text + ") And Qty>0"
                    Else
                    msqlstr = "Select sum(Case When Store in ('100085','100069','100027','100047','100136','100160','100179') And Code not like 'Scrap%' And Wasteflag='' Then Stock.Qty Else 0 End) as Fk1," _
                            & " SUM(Case When WasteFlag = 'R' And Subtype='MP' And Store in ('100168','100171','100174','100181') Then Stock.Qty Else 0 End) as RL," _
                            & " SUM(Case When WasteFlag = 'R' And Subtype='MP' And Store in ('100169','100172','100173','100180') Then Stock.Qty Else 0 End) as RLFinal," _
                            & " SUM(Case When Store in ('100167','100170','100175') and  Subtype='MP' Then Stock.Qty Else 0 End) as Prime," _
                            & " SUM(Case When Store in ('100085','100069','100027','100047','100136','100160','100179') And Code not like 'Scrap%' And Wasteflag='' Then Stock.Qty2 Else 0 End) as Fk2," _
                            & " SUM(Case When WasteFlag = 'W' And Code = 'SCRAP' And Subtype='MP'  Then Stock.Qty Else 0 End) as Scrap," _
                            & " SUM(Case When WasteFlag = 'W' And Code = 'PEELING SCRAP' And Subtype='MP' Then Stock.Qty Else 0 End) as PeelingScrap," _
                            & " SUM(Case When WasteFlag = 'W' And Code not Like '%SCRAP%' And Code not Like 'WASTE%' And Subtype='MP' Then Stock.Qty Else 0 End) as Reject," _
                            & " SUM( Case When WasteFlag = 'L' And Subtype='MP' Then Stock.Qty Else 0 End) as BL1 From Stock " _
                            & " Where Branch='" + gBranch + "' ANd Wonumber in (" + txtWonumber.text + ") And Qty>0"
                    End If
                    mRecordSet.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
                    If mRecordSet.EOF <> True Then
                        Dim mDocDate As String
                        If gBranch = "HO" Then
                        mDocDate = FindValue("Select Top 1 isnull(Docdate,'') From Stock Where Branch='" + gBranch + "' ANd WoNumber in (" + txtWonumber.text + ") And Store in ('100085','100069','100027','100047','100136','100160','100179') And Qty >0")
                        Else
                        mDocDate = FindValue("Select Top 1 isnull(Docdate,'') From Stock Where Branch='" + gBranch + "' ANd WoNumber in (" + txtWonumber.text + ") And Store in ('100005') And Qty >0")
                        End If
                        If mDocDate <> "" Then
                            DTPCompeleteDate.Value = mDocDate
                        End If
                        'End If
                        
                        Dim mFinishQty As Double
                        If FindValue("Select Isnull(Sum(Qty),0) From Ordersstk Where Branch='" + gBranch + "' ANd YearCode+Type+Prefix+Sno+Srl in (Select WoParent from WorkOrder W Where branch='" + gBranch + "' and  Right(Type,1)<>'L' And YearCode+Type+Sno+Srl in (Select Distinct WoParent from WorkOrder Where branch='" + gBranch + "' and  YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ")))") <> "" Then
                            mFinishQty = FindValue("Select Isnull(Sum(Qty),0) From Ordersstk Where Branch='" + gBranch + "' ANd YearCode+Type+Prefix+Sno+Srl in (Select WoParent from WorkOrder W Where branch='" + gBranch + "' and  Right(Type,1)<>'L' And YearCode+Type+Sno+Srl in (Select Distinct WoParent from WorkOrder Where branch='" + gBranch + "' and YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ")))")
                        End If
                        
                        txtFK1.text = Val(mRecordSet!FK1)
                        'FindValue ("Select Sum(Qty) From Stock Where WoNumber in (" + txtWonumber.text + ") And Store in ('100085','100069','100027','100047','100136') And Code not like 'Scrap%' And Wasteflag=''")
                        'Dim mRit As New ADODB.Recordset
                        'Added by ritesh as per suraj reuirement on date 19th sep 2013
                        txtFk2.Visible = True
                        txtFk2.text = Val(mRecordSet!Fk2)
                        'FindValue ("Select Sum(Qty2) From Stock Where WoNumber in (" + txtWonumber.text + ") And Store in ('100085','100069','100027','100047','100136') And Code not like 'Scrap%' And Wasteflag=''")
                        txtFk2.text = Val(txtFk2.text)
                        ' Val(FindValue("Select Isnull(Sum(Qty2),0) From Stock S Where Wonumber in  (" + txtWonumber.text + ") And WasteFlag = 'W' And Code not Like 'SCRAP%' And Code not Like 'WASTE%' And Subtype='MP'")) + Val(FindValue("Select Isnull(Sum(Qty2),0) From Stock S Where Wonumber in (" + txtWonumber.text + ") And WasteFlag = 'R' And Subtype='MP'"))
                        TxtRl1.text = Val(mRecordSet!RL)
                        'FindValue ("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber in (" + txtWonumber.text + ") And WasteFlag = 'R' And Subtype='MP'")
                        TxtScrap1.text = Val(mRecordSet!Scrap)
                        'FindValue ("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber in  (" + txtWonumber.text + ") And WasteFlag = 'W' And Code Like 'SCRAP%' And Subtype='MP' And Type <> 'MMP'")
                        
                        txtPeelingScrap.text = Val(mRecordSet!PeelingScrap)
                        'FindValue ("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber in  (" + txtWonumber.text + ") And WasteFlag = 'W' And Code Like 'SCRAP%' And Subtype='MP' And Type ='MMP'")
                        
                        txtRLFinal = IIf(IsNull(mRecordSet!RLFinal) = True, 0, mRecordSet!RLFinal)
                        txtPrime = IIf(IsNull(mRecordSet!Prime) = True, 0, mRecordSet!Prime)
                        
                        TxtReject1.text = Val(mRecordSet!Reject)
                        'FindValue ("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber in  (" + txtWonumber.text + ") And WasteFlag = 'W' And Code not Like 'SCRAP%' And Code not Like 'WASTE%' And Subtype='MP'")
                        TxtBL1.text = Val(mRecordSet!Bl1)
                        'FindValue ("Select Isnull(Sum(Abs(Qty)),0) From Stock S Where Wonumber in (" + txtWonumber.text + ") And WasteFlag = 'L' And Subtype='MP'")
                        
                        'Percentage
                        txtFK1.text = Val(txtFK1.text)
                        '- Val(TxtRl1.text) - Val(TxtReject1.text)
                        If Val(txtFK1.text) <> 0 Then TxtFinishYield.text = Round(Val(txtFK1.text) / Val(TxtRm.text) * 100, 2)
                        'TxtFinishYield.text = TxtRm.text / txtFK1.text * 100
                        If Val(TxtRl1.text) <> 0 Then TxtRLPer.text = Round(Val(TxtRl1.text) / Val(TxtRm.text) * 100, 2)
                        If Val(TxtReject1.text) <> 0 And Val(TxtRm.text) <> 0 Then TxtrejectionPer.text = Round(Val(TxtReject1.text) / Val(TxtRm.text) * 100, 2)
                        If Val(TxtScrap1.text) <> 0 Then TxtScrapper.text = Round(Val(TxtScrap1.text) / Val(TxtRm.text) * 100, 2)
                        If Val(txtPeelingScrap.text) <> 0 Then TxtPeelingScrapPer.text = Round(Val(txtPeelingScrap.text) / Val(TxtRm.text) * 100, 2)
                        If Val(TxtBL1.text) <> 0 Then txtBlPer.text = Round(Val(TxtBL1.text) / Val(TxtRm.text) * 100, 2)
                        If Val(txtFK1.text) <> 0 Then TxtTotal1.text = Round(Val(txtFK1.text) + Val(TxtRl1.text) + Val(TxtScrap1.text) + Val(txtPeelingScrap.text) + Val(TxtReject1.text) + Val(TxtBL1.text) + Val(txtPrime.text) + Val(txtRLFinal.text), 2)
                        
                        If Val(txtPrime.text) <> 0 Then txtPrimeFPer.text = Val(Round(txtPrime.text / TxtRm.text * 100, 2))
                        If Val(txtRLFinal.text) <> 0 Then txtRLFFPer.text = Val(Round(txtRLFinal.text / TxtRm.text * 100, 2))
                        'Issue
                        Dim mFKg As Double
                        mFKg = FindValue("Select Isnull(Sum(Qty),0) From WorkOrder Where Branch='" + gBranch + "' ANd YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ")")
                        
                        TxtIssueFper.text = Round(Val(mFKg) / Val(TxtRm.text) * 100, 2)
                        
                        txtFK1.BackColor = vbYellow
                        txtFk2.BackColor = vbYellow
                        TxtRl1.BackColor = vbYellow
                        TxtScrap1.BackColor = vbYellow
                        TxtReject1.BackColor = vbYellow
                        txtPeelingScrap.BackColor = vbYellow
                        txtPrime.BackColor = vbYellow
                        txtRLFinal.BackColor = vbYellow
                        
                    End If
                    mRecordSet.Close
                End If
    End With
  Unload frmpickdata
End Sub

Private Sub cmdcancel_Click()
    TextBoxBlank Me
End Sub

Private Sub cmdexit_Click()
    Unload frmmain
    Unload Me
End Sub

Private Sub CmdFinishAuth_Click()
    If CmdFinishAuth.Caption = "Authorise" Then
        txtFK1.BackColor = vbGreen
        txtFk2.BackColor = vbGreen
        CmdFinishAuth.Caption = "Unauthorise"
    Else
        txtFK1.BackColor = vbYellow
        txtFk2.BackColor = vbYellow
        CmdFinishAuth.Caption = "Authorise"
    End If
End Sub



Private Sub CmdPrimeAuth_Click()
     If CmdPrimeAuth.Caption = "Authorise" Then
        txtPrime.BackColor = vbGreen
        CmdPrimeAuth.Caption = "Unauthorise"
     Else
        TxtReject1.BackColor = vbYellow
        CmdPrimeAuth.Caption = "Authorise"
     End If

End Sub

Private Sub cmdprint_Click()
    cmdSave.Enabled = False
    printdoc.getdesigndata "WO"
    printdoc.Top = (Me.Height - printdoc.Height) / 2
    printdoc.Left = (Me.Width - printdoc.Width) / 2
    'Printdoc.txtcopy.Visible = True
    'Text1.Visible = True
    printdoc.Visible = True
End Sub

Private Sub CmdRLFinalAuth_Click()
     If CmdRLFinalAuth.Caption = "Authorise" Then
        txtRLFinal.BackColor = vbGreen
        CmdRLFinalAuth.Caption = "Unauthorise"
     Else
        CmdRLFinalAuth.BackColor = vbYellow
        CmdRLFinalAuth.Caption = "Authorise"
     End If

End Sub

Private Sub cmdsave_Click()
   ' If Val(txtFk2.text) <> Val(TxtRmk2.text) Then
   '     MsgBox "Pcs not match", vbOKOnly + vbInformation
   '     Exit Sub
   ' End If
   Dim mDate As String
   mDate = Format(Now, "DD-MMM-YYYY")
    gYearcode = GetPrefix(mDate)
    If txtFK1.BackColor = vbYellow Then
        MsgBox "Authorisation not completed", vbOKOnly + vbInformation
        Exit Sub
    End If
'    If Val(txtFK1.text) = 0 Then
'        MsgBox "Finish qty not entered", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    TxtTotal1.text = IIf(txtFK1.BackColor = vbGreen, Val(txtFK1.text), 0) + IIf(TxtRl1.BackColor = vbGreen, Val(TxtRl1.text), 0) + IIf(TxtReject1.BackColor = vbGreen, Val(TxtReject1.text), 0) + IIf(TxtScrap1.BackColor = vbGreen, Val(TxtScrap1.text), 0) + IIf(txtPeelingScrap.BackColor = vbGreen, Val(txtPeelingScrap.text), 0) + IIf(txtPrime.BackColor = vbGreen, Val(txtPrime.text), 0) + IIf(txtRLFinal.BackColor = vbGreen, Val(txtRLFinal.text), 0)
    
    
    If IIf(txtFK1.BackColor = vbGreen, Val(txtFK1.text), 0) + IIf(TxtRl1.BackColor = vbGreen, Val(TxtRl1.text), 0) + IIf(TxtReject1.BackColor = vbGreen, Val(TxtReject1.text), 0) + IIf(TxtScrap1.BackColor = vbGreen, Val(TxtScrap1.text), 0) + IIf(txtPeelingScrap.BackColor = vbGreen, Val(txtPeelingScrap.text), 0) + IIf(txtPrime.BackColor = vbGreen, Val(txtPrime.text), 0) + IIf(txtRLFinal.BackColor = vbGreen, Val(txtRLFinal.text), 0) <= Val(TxtRm.text) Then
        'TxtBL1.text = Val(TxtRm.text) - Val(txtFK1.text) + Val(TxtRl1.text) + Val(TxtReject1.text) + Val(TxtScrap1.text)
        TxtBL1.text = Val(TxtRm.text) - Val(TxtTotal1.text)
    Else
        TxtBL1.text = 0
    End If
    
    TxtTotal1.text = IIf(txtFK1.BackColor = vbGreen, Val(txtFK1.text), 0) + IIf(TxtRl1.BackColor = vbGreen, Val(TxtRl1.text), 0) + IIf(TxtReject1.BackColor = vbGreen, Val(TxtReject1.text), 0) + IIf(TxtScrap1.BackColor = vbGreen, Val(TxtScrap1.text), 0) + Val(TxtBL1.text) + IIf(txtPeelingScrap.BackColor = vbGreen, Val(txtPeelingScrap.text), 0) + IIf(txtPrime.BackColor = vbGreen, Val(txtPrime.text), 0) + IIf(txtRLFinal.BackColor = vbGreen, Val(txtRLFinal.text), 0)
    Dim msrl As String
    msrl = FindValue("Select Isnull(Max(isnull(Srl,'')),'') From YieldSheet Where Branch = '" + gBranch + "' And Yearcode ='" + gYearcode + "'")
    msrl = GetSnoIncrease(msrl, 6)
    If Val(TxtTotal1.text) <> Val(TxtRm.text) Then
        MsgBox "Total not match with RM", vbOKOnly + vbInformation
        Exit Sub
    Else
        Dim mRecordSet As New ADODB.Recordset, msqlstr As String
        mRecordSet.CursorLocation = adUseClient
        mRecordSet.Open "Select YearCode+Type+Prefix+Srl as Link,YearCode,Branch,Code,xThk,xOd,xGrade,xRadius,xLength,xNoi,xWfi,xSpec From WorkOrder Where branch='" + gBranch + "' and  YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ")", CnnDatabase, adOpenDynamic, adLockReadOnly
        If mRecordSet.EOF <> True Then
            Do While mRecordSet.EOF <> True
                If FindValue("SELECT isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet'") = "" Then
                    CnnDatabase.Execute "Create table YieldSheet  (PlanningCopyNo varchar(50),Docdate  Datetime,FinishKgs Money,FinishNos Money,RMKgs Money ,RMNos Money,RL Money,Scrap Money,Wastage Money,Rejected Money,Loss Money) "
                End If
                
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='IssueYield'") = "" Then
                    CnnDatabase.Execute "Alter table YieldSheet Add  (IssueYield Money) "
                End If
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='PeelingScrap'") = "" Then
                    CnnDatabase.Execute "Alter table YieldSheet Add  (PeelingScrap Money) "
                End If
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='PeelingScrapPer'") = "" Then
                      CnnDatabase.Execute "Alter table YieldSheet Add  (PeelingScrapPer Money) "
                End If
                
                
                CnnDatabase.Execute "Delete From YieldSheet Where PlanningCopyNo = '" + mRecordSet.Fields(0) + "'"
                
                msqlstr = "Insert into Yieldsheet (Branch,Yearcode,Srl,PlanningCopyNo,Docdate,FinishKgs,FinishNos,RMKgs,RMNos,RL,Scrap,Wastage,Rejected,Loss,IssueYield,PeelingScrap,PeelingScrapPer,Prime,RLFinal) Values " _
                        & " ('" + gBranch + "','" + gYearcode + "','" + msrl + "','" + mRecordSet.Fields(0) + "','" + Format(Now, "dd-mmm-yyyy") + "'," & txtFK1.text & "," & txtFk2.text & ", " & TxtRm.text & "," & TxtRmk2.text & ", " _
                        & " " & IIf(TxtRl1.BackColor = vbGreen, TxtRl1.text, 0) & "," & IIf(TxtScrap1.BackColor = vbGreen, TxtScrap1.text, 0) & ",0," & IIf(TxtReject1.BackColor = vbGreen, TxtReject1.text, 0) & ", " & TxtBL1.text & "," & TxtIssueFper.text & ", " & IIf(txtPeelingScrap.BackColor = vbGreen, Val(txtPeelingScrap.text), 0) & "," & Val(TxtPeelingScrapPer.text) & "," & IIf(txtPrime.BackColor = vbGreen, Val(txtPrime.text), 0) & "," & IIf(txtRLFinal.BackColor = vbGreen, Val(txtRLFinal.text), 0) & " )"
                
                CnnDatabase.Execute msqlstr
                
                Dim mTempstock As New ADODB.Recordset
                If gBranch = "HO" Then
                mTempstock.Open "Select WoNumber,Sum(Qty) as Qty,Sum(Qty2) as Qty2 From Stock Where WoNumber in (" + txtWonumber.text + ") And Store in ('100085','100069','100027','100047','100136','100160') And Code not like 'Scrap%' And Wasteflag='' Group By WoNumber", CnnDatabase, adOpenDynamic, adLockReadOnly
                Else
                mTempstock.Open "Select WoNumber,Sum(Qty) as Qty,Sum(Qty2) as Qty2 From Stock Where WoNumber in (" + txtWonumber.text + ") And Store in ('100005') And Code not like 'Scrap%' And Wasteflag='' Group By WoNumber", CnnDatabase, adOpenDynamic, adLockReadOnly
                End If
                If mTempstock.EOF <> True Then
                    Do While mTempstock.EOF <> True
                        CnnDatabase.Execute "Update WorkOrder Set Pending2 = 0,Pending = 0 Where branch='" + gBranch + "' And  YearCode+Type+Prefix+Srl in ('" & mTempstock.Fields(0) & "')"
                        mTempstock.MoveNext
                    Loop
                End If
                mTempstock.Close
                
                
                If Val(TxtBL1.text) <> 0 Then
                    Dim rsSTock As New ADODB.Recordset
                    If mStore <> "" Then
                        OpenRsAdd rsSTock, "Stock", ""
                        With rsSTock
                           .AddNew
                           Call NullValueChange(rsSTock)
                           !YearCode = mRecordSet!YearCode
                           !MainType = "IV"
                           !Subtype = "MP"
                           !Type = "BLL"
                           !Prefix = "        "
                           !srl = GetSnoIncrease("", 6, "Stock", "Srl", "Branch='" + gBranch + "' And YearCode = '" + mRecordSet!YearCode + "' and Type ='BLL'")
                           !Branch = mRecordSet!Branch
                           !sno = "00001"
                           !Code = mRecordSet!Code
                           !Notinstock = 0
                           !QCDone = 1
                           !wt = 0
                           !QCRequire = 1
                           !CurrName = "INR"
                           !CurrRate = 1
                           !Qty = Round(Val(TxtBL1.text), 3) / Val(mRecordSet.RecordCount)
                           !Qty2 = 0
                           !Unit = "Kgs"
                           !PerUnit = "Kgs"
                           !Wasteflag = "L"
                           !Rate = 0
                           !Amt = 0
                           !Store = mStore
                           !Authorise = "A01"
                           !Authids = gUser
                           !cancelled = 0
                           !WoNumber = mRecordSet!Link
                           !EnteredBy = gUser
                           !xThk = mRecordSet!xThk
                           !xOd = mRecordSet!xOd
                           !xLength = mRecordSet!xLength
                           !xNoi = mRecordSet!xNoi
                           !xWFi = mRecordSet!xWFi
                           !xSpec = mRecordSet!xSpec
                           !xGrade = mRecordSet!xGrade
                           !xRadius = mRecordSet!xRadius
                           !Docdate = Format(Now, "DD-MMM-YYYY")
                           .Update
                        End With
                        rsSTock.Close
                    End If
                End If
                mRecordSet.MoveNext
            Loop
        End If
        mRecordSet.Close
        cmdprint_Click
    End If
End Sub

Private Sub CmdYPrint_Click()
    txtWonumber.text = ""
    With frmpickdata
            Dim mRit As New ADODB.Recordset, mWoNo As String
'            mRit.Open "Select Distinct PlanningCopyNo From YieldSheet S", CnnDatabase, adOpenDynamic, adLockReadOnly
'            If mRit.EOF <> True Then
'                Do While mRit.EOF <> True
'                    mWoNo = mWoNo + "'" + mRit.Fields(0) + "',"
'                    mRit.MoveNext
'                Loop
'            End If
'            mRit.Close
'            If mWoNo <> "" Then
'                 mWoNo = Mid(mWoNo, 1, Len(mWoNo) - 1)
'            End If
'            If mWoNo <> "" Then
               .mRepStr = " from workorder as a" & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " Where A.Branch ='" + gBranch + "' and A.Docdate between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "'  and '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' And A.yearcode+A.Type+A.Prefix+A.Srl in (Select Distinct PlanningCopyNo From YieldSheet S Where Branch = '" + gBranch + "') And  a.Pending=0 And Right(A.Type,1) = 'L'" & _
                    " order by a.docdate,a.type,a.srl"
            'Else
            '    MsgBox "Data not found", vbCritical
            '    Exit Sub
           ' End If
                .mRepCode = "PICKDATA - WORKORDER"
                .LblHeading.Caption = "Pick from Work Order"
                .Tag = "WorkOrder"
                .mMultiSelect = True
                .Show vbModal
                txtWonumber.text = .Tag
                If .Tag <> "" Then
                    CmdFinishAuth.Visible = False
                    OptRejAuth.Visible = False
                    OPTRLAuthorise.Visible = False
                    OptScrapAuth.Visible = False
                    
                    OptPeelingScrap.Visible = False
                    
                    
                    Dim mTotalLot As String
                    TxtRm.text = FindValue("Select Isnull(Sum(Qty),0) From WorkOrderstk Where Branch='" + gBranch + "' ANd  YearCode+Type+Prefix+Srl in  (" + txtWonumber.text + ")")
                    'Added by ritesh as per suraj reuirement on date 19th sep 2013
                    TxtRmk2.text = FindValue("Select Isnull(Sum(Qty2),0) From WorkOrderstk Where Branch='" + gBranch + "' ANd YearCode+Type+Prefix+Srl in  (" + txtWonumber.text + ")")
                    TxtRmk2.Visible = True
                    Dim mDt As String
                    If gBranch = "HO" Then
                    mDt = FindValue("Select Top 1 isnull(Docdate,'') From Stock Where Branch='" + gBranch + "' ANd  WoNumber in (" + txtWonumber.text + ") And Store in ('100085','100069','100027','100047','100136') And Qty >0")
                    Else
                    mDt = FindValue("Select Top 1 isnull(Docdate,'') From Stock Where Branch='" + gBranch + "' ANd  WoNumber in (" + txtWonumber.text + ") And Store in ('100005') And Qty >0")
                    End If
                    If mDt <> "" Then
                        DTPCompeleteDate.Value = Format(mDt, "DD/MM/YYYY")
                    End If
                    Dim mFinishQty As Double
                    If FindValue("Select Isnull(Sum(Qty),0) From Ordersstk Where Branch='" + gBranch + "' ANd YearCode+Type+Prefix+Sno+Srl in (Select WoParent from WorkOrder W Where Branch='" + gBranch + "' ANd  Right(Type,1)<>'L' And YearCode+Type+Sno+Srl in (Select Distinct WoParent from WorkOrder Where branch='" + gBranch + "' And YearCode+Type+Prefix+Srl  in (" + txtWonumber.text + ")))") <> "" Then
                        mFinishQty = FindValue("Select Isnull(Sum(Qty),0) From Ordersstk Where Branch='" + gBranch + "' ANd YearCode+Type+Prefix+Sno+Srl in (Select WoParent from WorkOrder W Where Right(Type,1)<>'L' And YearCode+Type+Sno+Srl in (Select Distinct WoParent from WorkOrder Where  branch='" + gBranch + "' And  YearCode+Type+Prefix+Srl  in (" + txtWonumber.text + ")))")
                    End If
                    txtFK1.text = FindValue("Select Isnull((Abs(FinishKgs)),0) From Yieldsheet S Where Branch='" + gBranch + "' ANd  PlanningCopyNO in (" + txtWonumber.text + ")")
                    txtFk2.text = FindValue("Select Isnull((Abs(FinishNos)),0) From Yieldsheet S Where Branch='" + gBranch + "' ANd  PlanningCopyNO in (" + txtWonumber.text + ")")
                    
                    txtFk2.Visible = True
                    txtFk2.text = Val(txtFk2.text)
                    TxtBL1.text = FindValue("Select Isnull((Abs(Loss)),0) From Yieldsheet S Where Branch='" + gBranch + "' ANd PlanningCopyNO in (" + txtWonumber.text + ")")
                    TxtRl1.text = FindValue("Select Isnull((Abs(RL)),0) From Yieldsheet S Where Branch='" + gBranch + "' ANd PlanningCopyNO in (" + txtWonumber.text + ")")
                    TxtReject1.text = FindValue("Select Isnull((Abs(Rejected)),0) From Yieldsheet S Where Branch='" + gBranch + "' ANd  PlanningCopyNO in (" + txtWonumber.text + ")")
                    txtFK1.text = Val(txtFK1.text)
                    '- Val(TxtRl1.text) - Val(TxtReject1.text)
                    txtPeelingScrap.text = FindValue("Select Isnull(Sum(Qty),0) From Stock S Where Branch='" + gBranch + "' ANd  Wonumber in  (" + txtWonumber.text + ") And WasteFlag = 'W' And Code = 'PEELING SCRAP' And Subtype='MP' ")
                    TxtScrap1.text = FindValue("Select Isnull(Sum(Qty),0) From Stock S Where Branch='" + gBranch + "' ANd Wonumber in  (" + txtWonumber.text + ") And WasteFlag = 'W' And Code = 'SCRAP' And Subtype='MP'")
                     
                    txtRLFinal = FindValue("Select Isnull((Abs(RLFinal)),0) From Yieldsheet S Where Branch='" + gBranch + "' ANd PlanningCopyNO in (" + txtWonumber.text + ")")
                    txtPrime = FindValue("Select Isnull((Abs(Prime)),0) From Yieldsheet S Where Branch='" + gBranch + "' ANd PlanningCopyNO in (" + txtWonumber.text + ")")
                     
                    If Val(txtPrime.text) <> 0 Then txtPrimeFPer.text = Round(txtPrime.text / TxtRm.text * 100, 2)
                    If Val(txtRLFinal.text) <> 0 Then txtRLFFPer.text = Round(txtRLFinal.text / TxtRm.text * 100, 2)
                        
                     
                     'Percentage
                    If Val(txtFK1.text) <> 0 Then TxtFinishYield.text = Round(Val(txtFK1.text) / Val(TxtRm.text) * 100, 2)
                    'TxtFinishYield.text = TxtRm.text / txtFK1.text * 100
                    If Val(TxtRl1.text) <> 0 Then TxtRLPer.text = Round(Val(TxtRl1.text) / Val(TxtRm.text) * 100, 2)
                    If Val(TxtReject1.text) <> 0 And Val(TxtRm.text) <> 0 Then TxtrejectionPer.text = Round(Val(TxtReject1.text) / Val(TxtRm.text) * 100, 2)
                    If Val(TxtScrap1.text) <> 0 Then TxtScrapper.text = Round(Val(TxtScrap1.text) / Val(TxtRm.text) * 100, 2)
                    If Val(TxtBL1.text) <> 0 Then txtBlPer.text = Round(Val(TxtBL1.text) / Val(TxtRm.text) * 100, 2)
                    If Val(txtFK1.text) <> 0 Then TxtTotal1.text = Round(Val(txtFK1.text) + Val(TxtRl1.text) + Val(TxtScrap1.text) + Val(TxtReject1.text) + Val(TxtBL1.text) + Val(txtPeelingScrap.text) + Val(txtPrime.text) + Val(txtRLFinal.text), 2)
                    If Val(txtPeelingScrap.text) <> 0 Then TxtPeelingScrapPer.text = Round(Val(txtPeelingScrap.text) / Val(TxtRm.text) * 100, 2)
                    Dim mFKg As Double
                    mFKg = FindValue("Select Isnull(Sum(Qty),0) From WorkOrder Where Branch='" + gBranch + "' ANd YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ")")
                    TxtIssueFper.text = Round(Val(mFKg) / Val(TxtRm.text) * 100, 3)
                End If
    End With
  Unload frmpickdata
  cmdPrint.Enabled = True
  cmdSave.Enabled = False
End Sub

Private Sub Form_Load()
'    gBranch = "SLCHND"
    gBranch = "HO"
    formcenter FrmYeild
    cmdPrint.Enabled = False
    
    If FindValue("SELECT isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet'") = "" Then
                    CnnDatabase.Execute "Create table YieldSheet  (PlanningCopyNo varchar(50),Docdate  Datetime,FinishKgs Money,FinishNos Money,RMKgs Money ,RMNos Money,RL Money,Scrap Money,Wastage Money,Rejected Money,Loss Money) "
                End If
                
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='IssueYield'") = "" Then
                    CnnDatabase.Execute "Alter table YieldSheet Add  (IssueYield Money) "
                End If
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='PeelingScrap'") = "" Then
                    CnnDatabase.Execute "Alter table YieldSheet Add  (PeelingScrap Money) "
                End If
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='PeelingScrapPer'") = "" Then
                      CnnDatabase.Execute "Alter table YieldSheet Add  (PeelingScrapPer Money) "
                End If
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='Branch'") = "" Then
                    mStr = "Alter table YieldSheet Add  Branch Varchar(6) "
                    CnnDatabase.Execute mStr
                    CnnDatabase.Execute "Update YieldSheet Set Branch ='" + gBranch + "'"
                    
                End If
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='YEarcode'") = "" Then
                    CnnDatabase.Execute "Alter table YieldSheet Add  Yearcode varchar(50) "
                End If
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='Srl'") = "" Then
                    CnnDatabase.Execute "Alter table YieldSheet Add Srl varchar(50) "
                End If
                
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='RLFinal'") = "" Then
                      CnnDatabase.Execute "Alter table YieldSheet Add  RLFinal Money "
                      CnnDatabase.Execute "Update YieldSheet Set  RLFinal =0"
                End If
                
                If FindValue("SELECT isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'YieldSheet' And Column_Name ='Prime'") = "" Then
                      CnnDatabase.Execute "Alter table YieldSheet Add  Prime Money "
                      CnnDatabase.Execute "Update YieldSheet Set  Prime =0"
                End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    End
End Sub

Private Sub OptPeelingScrap_Click()
    If OptPeelingScrap.Caption = "Authorise" Then
        txtPeelingScrap.BackColor = vbGreen
        OptPeelingScrap.Caption = "Unauthorise"
    Else
        txtPeelingScrap.BackColor = vbYellow
        OptPeelingScrap.Caption = "Authorise"
    End If

End Sub

Private Sub OptRejAuth_Click()
     If OptRejAuth.Caption = "Authorise" Then
        'TxtReject1.text = FindValue("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber in  (" + txtWonumber.text + ") And WasteFlag = 'W' And Code not Like 'SCRAP%' And Code not Like 'WASTE%' And Subtype='MP'")
        'If Val(TxtReject1.text) <> 0 And Val(TxtRm.text) <> 0 Then TxtrejectionPer.text = Round(Val(TxtReject1.text) / Val(TxtRm.text) * 100, 3)
        TxtReject1.BackColor = vbGreen
        OptRejAuth.Caption = "Unauthorise"
     Else
        TxtReject1.BackColor = vbYellow
        OptRejAuth.Caption = "Authorise"
     End If
End Sub

Private Sub OptRejUnAuth_Click()
    If OptRejAuth.Value = True Then
        TxtReject1.text = 0
        TxtrejectionPer.text = 0
    End If
End Sub

Private Sub OPTRLAuthorise_Click()
    If OPTRLAuthorise.Caption = "Authorise" Then
        TxtRl1.BackColor = vbGreen
        OPTRLAuthorise.Caption = "Unauthorise"
    Else
        TxtRl1.BackColor = vbYellow
        OPTRLAuthorise.Caption = "Authorise"
    End If
End Sub

Private Sub OPTRLUnAuthorise_Click()
    If OPTRLUnAuthorise.Value = True Then
        TxtRl1.text = 0
        TxtRLPer.text = 0
    End If
End Sub

Private Sub OptScrapAuth_Click()
     If OptScrapAuth.Caption = "Authorise" Then
        'TxtScrap1.text = FindValue("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber in  (" + txtWonumber.text + ") And WasteFlag = 'W' And Code Like 'SCRAP%' And Subtype='MP'")
        'If Val(TxtScrap1.text) <> 0 Then TxtScrapper.text = Round(Val(TxtScrap1.text) / Val(TxtRm.text) * 100, 3)
        TxtScrap1.BackColor = vbGreen
        OptScrapAuth.Caption = "Unauthorise"
     Else
        TxtScrap1.BackColor = vbYellow
        OptScrapAuth.Caption = "Authorise"
     End If
End Sub

Private Sub OptScrapUnAuth_Click()
    If OptScrapUnAuth.Value = True Then
        TxtScrapper.text = 0
        TxtScrap1.text = 0
    End If
End Sub

Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
   ' txtcopy.Visible = False
End Sub
Private Sub printdoc_printdoc()
    pointerglass
    Call PrintVoucher(txtWonumber.text, printdoc.mdesignname)
    printdoc.Visible = False
    'txtcopy.Visible = True
    pointerdefault
End Sub

'*** The Number of Printout of TC ***

Private Function PrintVoucher(xsrl As String, xdesignname As String)
    Dim msqlstr As String, mpage As String, i As Integer
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    mpage = 1
    For i = 0 To mpage - 1
    Dim rsDocDesign As New ADODB.Recordset
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "Select * from " + gnTfatSet + ".dbo.tfatformats where code='" + xdesignname + "'", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            mBodyTop = Val(Mid(rsDocDesign.Fields("Dividers"), 7, 5))
            mBodyBottom = Val(Mid(rsDocDesign.Fields("Dividers"), 13, 5))
            mBase1 = "TCmaster"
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
        rsDocDesign.Open "Select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
'            msqlstr = " from WorkOrder " _
'                & " Inner Join AddonWO on WorkOrder.YearCode= AddonWO.YearCode And WorkOrder.Type=AddonWo.Type And WorkOrder.Prefix=AddonWo.Prefix and WorkOrder.Srl = AddonWo.Srl " _
'                & " Left Outer Join Stock on Stock.WoNumber = WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl " _
'                & " Left Outer Join WorkOrder W on WorkOrder.WoParent = W.YearCode+W.Type+W.Sno+W.Srl And Right(W.Type,1)<>'L'" _
'                & " Left Outer Join Ordersstk On W.WoParent = Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+ORdersstk.Sno+Ordersstk.Srl " _
'                & " Where WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl = '" + txtWonumber.text + "' Group By WorkOrder.YearCode,WorkOrder.Type,WorkOrder.Prefix,WorkOrder.Srl,Ordersstk.Qty,Ordersstk.Qty2"

'            msqlstr = " From WorkOrder " _
'                & " Inner Join AddonWO on WorkOrder.YearCode=AddonWO.YearCode And WorkOrder.Type=AddonWo.Type And WorkOrder.Prefix=AddonWo.Prefix and WorkOrder.Srl=AddonWo.Srl " _
'                & " left outer join Stock F on F.WONumber=WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl and F.Qty>0 and F.Store in ('100085','100069','100027','100047','100136') And F.Code not like 'Scrap%' and F.Wasteflag=''" _
'                & " left outer join Stock S on S.WONumber=WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl and S.WasteFlag='W' and S.Code like 'SCRAP%' " _
'                & " left outer join Stock W1 on W1.WONumber=WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl and W1.WasteFlag='W' and (W1.Code not Like 'SCRAP%' And W1.Code not Like 'WASTE%') " _
'                & " left outer join Stock L on L.WONumber=WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl and L.WasteFlag='L' " _
'                & " Left Outer Join WorkOrder W on WorkOrder.WoParent = W.YearCode+W.Type+W.Sno+W.Srl And Right(W.Type,1)<>'L' " _
'                & " Left Outer Join Ordersstk On W.WoParent = Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+ORdersstk.Sno+Ordersstk.Srl " _
'                & " Left Outer Join IndentStk On W.WoParent = IndentStk.YearCode+IndentStk.Type+IndentStk.Prefix+IndentStk.Sno+IndentStk.Srl " _
'                & " Inner Join WorkOrderSTK WS on ws.YearCode+ws.Type+ws.Prefix+ws.Srl=WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl " _
'                & " Where WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl In  (" + txtWonumber.text + ") " _
'                & " Group By WorkOrder.YearCode,WorkOrder.Type,WorkOrder.Prefix,WorkOrder.Srl,Ordersstk.Qty,Ordersstk.Qty2,AddonWo.F201,W.WOParent,Workorder.WOParent,Workorder.QTY,WS.Qty,IndentStk.Qty "
'
               msqlstr = "  from yieldsheet " _
                       & " Inner Join WorkOrder W ON W.YearCode+W.Type+W.Prefix+W.Srl = Yieldsheet.PlanningCopyNo " _
                       & "  left outer Join Workorder W1 On W.Woparent = W1.Yearcode+W1.Type+W1.Sno+W1.Srl " _
                       & "  Left Outer Join Ordersstk  on W1.Woparent = Ordersstk.Yearcode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl " _
                       & " Left Outer Join Master M on Ordersstk.Party = M.Code Where  PlanningCopyno  In  (" + txtWonumber.text + ")"
            Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        
        'Col.Header Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
'            msqlstr = " from WorkOrder " _
'                & " Inner Join AddonWO on WorkOrder.YearCode= AddonWO.YearCode And WorkOrder.Type=AddonWo.Type And WorkOrder.Prefix=AddonWo.Prefix and WorkOrder.Srl = AddonWo.Srl " _
'                & " Left Outer Join Stock on Stock.WoNumber = WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl " _
'                & " Left Outer Join WorkOrder W on WorkOrder.WoParent = W.YearCode+W.Type+W.Sno+W.Srl And Right(W.Type,1)<>'L'" _
'                & " Left Outer Join Ordersstk On W.WoParent = Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+ORdersstk.Sno+Ordersstk.Srl " _
'                & " Where WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl = '" + txtWonumber.text + "'  Group By WorkOrder.YearCode,WorkOrder.Type,WorkOrder.Prefix,WorkOrder.Srl,WorkOrder.WoParent,AddonWO.F201,Ordersstk.Qty,Ordersstk.Qty2"
'
'            msqlstr = " From WorkOrder " _
'                & " Inner Join AddonWO on WorkOrder.YearCode=AddonWO.YearCode And WorkOrder.Type=AddonWo.Type And WorkOrder.Prefix=AddonWo.Prefix and WorkOrder.Srl=AddonWo.Srl " _
'                & " left outer join Stock F on F.WONumber=WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl and F.Qty>0 and F.Store in ('100085','100069','100027','100047','100136') And F.Code not like 'Scrap%' and F.Wasteflag=''" _
'                & " left outer join Stock S on S.WONumber=WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl and S.WasteFlag='W' and S.Code like 'SCRAP%' " _
'                & " left outer join Stock W1 on W1.WONumber=WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl and W1.WasteFlag='W' and (W1.Code not Like 'SCRAP%' And W1.Code not Like 'WASTE%') " _
'                & " left outer join Stock L on L.WONumber=WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl and L.WasteFlag='L' " _
'                & " Left Outer Join WorkOrder W on WorkOrder.WoParent = W.YearCode+W.Type+W.Sno+W.Srl And Right(W.Type,1)<>'L' " _
'                & " Left Outer Join Ordersstk On W.WoParent = Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+ORdersstk.Sno+Ordersstk.Srl " _
'                & " Left Outer Join IndentStk On W.WoParent = IndentStk.YearCode+IndentStk.Type+IndentStk.Prefix+IndentStk.Sno+IndentStk.Srl " _
'                & " Inner Join WorkOrderSTK WS on ws.YearCode+ws.Type+ws.Prefix+ws.Srl=WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl " _
'                & " Where WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl in (" + txtWonumber.text + ") " _
'                & " Group By WorkOrder.YearCode,WorkOrder.Type,WorkOrder.Prefix,WorkOrder.Srl,Ordersstk.Qty,Ordersstk.Qty2,AddonWo.F201,W.WOParent,Workorder.WOParent,Workorder.QTY,WS.Qty,IndentStk.Qty  "
'
            msqlstr = "  from yieldsheet " _
                       & " Inner Join WorkOrder W ON W.YearCode+W.Type+W.Prefix+W.Srl = Yieldsheet.PlanningCopyNo " _
                       & "  left outer Join Workorder W1 On W.Woparent = W1.Yearcode+W1.Type+W1.Sno+W1.Srl " _
                        & "  Left Outer Join Ordersstk  on W1.Woparent = Ordersstk.Yearcode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl " _
                       & " Left Outer Join Master M on Ordersstk.Party = M.Code Where  PlanningCopyno  In  (" + txtWonumber.text + ")"
                       Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        
        lastpage = True
        'Footer Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            'msqlstr = " from AddonSG" _
            '    & " Left Outer Join Stock on Stock.YearCode=Left(AddonSG.F001,11) And Stock.Branch=AddonSG.Branch " _
            '    & "   And Stock.Type=SubString(AddonSG.F012,12,3) And Stock.Prefix=SubString(AddonSG.F012,15,8)" _
            '    & "   And Stock.Sno=SubString(AddonSG.F012,23,5) And Stock.Srl=SubString(AddonSG.F012,28,7)"
'            msqlstr = " from WorkOrder " _
'                & " Inner Join AddonWO on WorkOrder.YearCode= AddonWO.YearCode And WorkOrder.Type=AddonWo.Type And WorkOrder.Prefix=AddonWo.Prefix and WorkOrder.Srl = AddonWo.Srl " _
'                & " Left Outer Join Stock on Stock.WoNumber = WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl And Stock.Subtype='MP' " _
'                & " Where WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl in (" + txtWonumber.text + ")  Group By WorkOrder.YearCode,WorkOrder.Type,WorkOrder.Prefix,WorkOrder.Srl"
'
            msqlstr = "  from yieldsheet " _
                       & " Inner Join WorkOrder W ON W.YearCode+W.Type+W.Prefix+W.Srl = Yieldsheet.PlanningCopyNo " _
                       & "  left outer Join Workorder W1 On W.Woparent = W1.Yearcode+W1.Type+W1.Sno+W1.Srl " _
                        & "  Left Outer Join Ordersstk  on W1.Woparent = Ordersstk.Yearcode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl " _
                       & " Left Outer Join Master M on Ordersstk.Party = M.Code Where  PlanningCopyno  In  (" + txtWonumber.text + ")"
                       Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        Printer.EndDoc
        firstpage = False
        multiplepage = False
        lastpage = False
        pageno = 0
    Next
End Function


Private Sub printdoc1_cancelprint()
      printdoc1.Visible = False
End Sub

Private Sub printdoc1_printdoc()
     pointerglass
    Call PrintVoucher(txtWonumber.text, printdoc1.mdesignname)
    printdoc1.Visible = False
    'txtcopy.Visible = True
    pointerdefault
End Sub

Public Function GetPrefix(mDate As String) As String
    '10041103
    GetPrefix = ""
    mDate = MMddYY(mDate)
    GetPrefix = "0010104"
    GetPrefix = GetPrefix + IIf(Month(mDate) <= 3, CStr(Year(mDate) - 1), CStr(Year(mDate)))
End Function

