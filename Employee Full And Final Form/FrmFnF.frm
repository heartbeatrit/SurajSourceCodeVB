VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmFNF 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Employee Full & Final"
   ClientHeight    =   8655
   ClientLeft      =   225
   ClientTop       =   570
   ClientWidth     =   12870
   BeginProperty Font 
      Name            =   "Segoe UI Symbol"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   Picture         =   "FrmFnF.frx":0000
   ScaleHeight     =   8655
   ScaleWidth      =   12870
   Begin VB.TextBox lblGDays 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   2040
      TabIndex        =   122
      Top             =   5580
      Width           =   615
   End
   Begin VB.OptionButton OptNo 
      Appearance      =   0  'Flat
      BackColor       =   &H0080C0FF&
      Caption         =   "No"
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   9360
      Style           =   1  'Graphical
      TabIndex        =   121
      Top             =   7920
      Width           =   615
   End
   Begin VB.OptionButton OptYes 
      Appearance      =   0  'Flat
      BackColor       =   &H0080C0FF&
      Caption         =   "Yes"
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   8760
      Style           =   1  'Graphical
      TabIndex        =   120
      Top             =   7920
      Width           =   615
   End
   Begin EmployeeFullnFinal.printdoc printdoc1 
      Height          =   4005
      Left            =   3600
      TabIndex        =   118
      Top             =   3360
      Visible         =   0   'False
      Width           =   5175
      _extentx        =   9128
      _extenty        =   7064
   End
   Begin VB.TextBox txtOtherAmt 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   10320
      TabIndex        =   111
      Top             =   8670
      Width           =   1095
   End
   Begin VB.TextBox TxtCPL 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   5400
      TabIndex        =   109
      Top             =   5190
      Width           =   615
   End
   Begin VB.TextBox txtPLBal 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   2040
      TabIndex        =   108
      Top             =   5190
      Width           =   615
   End
   Begin VB.TextBox txtDays 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   10080
      TabIndex        =   4
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox txtLoanAmt 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   10320
      TabIndex        =   99
      Top             =   8310
      Width           =   1095
   End
   Begin VB.TextBox txtFWDAmt 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   10320
      Locked          =   -1  'True
      TabIndex        =   98
      Top             =   7950
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtBonus 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   10440
      TabIndex        =   78
      Top             =   6350
      Width           =   975
   End
   Begin VB.TextBox txtFWEAmt 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   10440
      TabIndex        =   77
      Top             =   5950
      Width           =   975
   End
   Begin VB.CommandButton CmdGenerate 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Generate"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11400
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   480
      Width           =   1215
   End
   Begin VB.ComboBox CmbBranch 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   6840
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   2295
   End
   Begin VB.ComboBox CmbComp 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   4215
   End
   Begin VB.ComboBox CmbParty 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1680
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   600
      Width           =   7455
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   11595
      TabIndex        =   103
      Top             =   3000
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmFnF.frx":4C6A3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1313452
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   10485
      TabIndex        =   104
      Top             =   3000
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmFnF.frx":4CBFD
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1313452
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   9360
      TabIndex        =   102
      Top             =   3000
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmFnF.frx":4D157
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1313452
   End
   Begin VB.TextBox lblGYear 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   4080
      TabIndex        =   119
      Top             =   5580
      Width           =   615
   End
   Begin VB.Label Label63 
      BackStyle       =   0  'Transparent
      Caption         =   "6"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   117
      Top             =   9720
      Width           =   375
   End
   Begin VB.Label Label62 
      BackStyle       =   0  'Transparent
      Caption         =   "5"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   116
      Top             =   9360
      Width           =   375
   End
   Begin VB.Label Label61 
      BackStyle       =   0  'Transparent
      Caption         =   "4"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   115
      Top             =   9000
      Width           =   375
   End
   Begin VB.Label Label60 
      BackStyle       =   0  'Transparent
      Caption         =   "3"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   114
      Top             =   8640
      Width           =   375
   End
   Begin VB.Label Label59 
      BackStyle       =   0  'Transparent
      Caption         =   "2"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   113
      Top             =   8280
      Width           =   375
   End
   Begin VB.Label Label56 
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   112
      Top             =   7920
      Width           =   375
   End
   Begin VB.Label Label54 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Other"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   110
      Top             =   8640
      Width           =   495
   End
   Begin VB.Line Line26 
      X1              =   720
      X2              =   13920
      Y1              =   9000
      Y2              =   9000
   End
   Begin VB.Label Label53 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "="
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6960
      TabIndex        =   107
      Top             =   5160
      Width           =   135
   End
   Begin VB.Label Label34 
      BackStyle       =   0  'Transparent
      Caption         =   "Days :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9360
      TabIndex        =   106
      Top             =   600
      Width           =   615
   End
   Begin VB.Label lblM 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "......"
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
      Height          =   285
      Left            =   840
      TabIndex        =   105
      Top             =   4000
      Visible         =   0   'False
      Width           =   6255
   End
   Begin VB.Label lblGTot 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   10440
      TabIndex        =   101
      Top             =   10440
      Width           =   645
   End
   Begin VB.Label Label51 
      BackStyle       =   0  'Transparent
      Caption         =   "Factory Wages Basic / Payable Final Amount = (A-B) 			"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4200
      TabIndex        =   100
      Top             =   10440
      Width           =   5415
   End
   Begin VB.Line Line25 
      X1              =   0
      X2              =   13200
      Y1              =   10440
      Y2              =   10440
   End
   Begin VB.Line Line18 
      X1              =   720
      X2              =   720
      Y1              =   7560
      Y2              =   10440
   End
   Begin VB.Label LblPtax 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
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
      Height          =   285
      Left            =   10320
      TabIndex        =   97
      Top             =   9735
      Width           =   135
   End
   Begin VB.Label lblPF 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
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
      Height          =   285
      Left            =   10320
      TabIndex        =   96
      Top             =   9405
      Width           =   135
   End
   Begin VB.Label lblESIC 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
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
      Height          =   285
      Left            =   10320
      TabIndex        =   95
      Top             =   9060
      Width           =   135
   End
   Begin VB.Label lblDTot 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "0000000"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   10440
      TabIndex        =   94
      Top             =   10155
      Width           =   840
   End
   Begin VB.Label Label58 
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL              B   ="
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4200
      TabIndex        =   93
      Top             =   10155
      Width           =   2295
   End
   Begin VB.Line Line24 
      X1              =   720
      X2              =   13920
      Y1              =   10080
      Y2              =   10080
   End
   Begin VB.Line Line23 
      X1              =   720
      X2              =   13920
      Y1              =   9720
      Y2              =   9720
   End
   Begin VB.Line Line22 
      X1              =   720
      X2              =   13920
      Y1              =   9360
      Y2              =   9360
   End
   Begin VB.Line Line21 
      X1              =   720
      X2              =   13920
      Y1              =   8640
      Y2              =   8640
   End
   Begin VB.Line Line20 
      X1              =   720
      X2              =   13920
      Y1              =   8280
      Y2              =   8280
   End
   Begin VB.Line Line19 
      X1              =   10080
      X2              =   10080
      Y1              =   7560
      Y2              =   10080
   End
   Begin VB.Line Line17 
      X1              =   0
      X2              =   0
      Y1              =   7560
      Y2              =   11040
   End
   Begin VB.Label Label57 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Professional Tax"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   92
      Top             =   9735
      Width           =   1425
   End
   Begin VB.Label lblPfmon 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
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
      Height          =   285
      Left            =   2760
      TabIndex        =   91
      Top             =   9405
      Width           =   135
   End
   Begin VB.Label Label55 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PF 12% of PF Basic"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   90
      Top             =   9360
      Width           =   1620
   End
   Begin VB.Label lblEsicGross 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   4200
      TabIndex        =   89
      Top             =   9060
      Width           =   870
   End
   Begin VB.Label Label52 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Gross Salary "
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3000
      TabIndex        =   88
      Top             =   9060
      Width           =   1155
   End
   Begin VB.Label lblESICMon 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Month"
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
      Height          =   285
      Left            =   2040
      TabIndex        =   87
      Top             =   9060
      Width           =   840
   End
   Begin VB.Label Label50 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Other ESIC"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   86
      Top             =   9060
      Width           =   930
   End
   Begin VB.Line Line16 
      X1              =   0
      X2              =   13200
      Y1              =   7560
      Y2              =   7560
   End
   Begin VB.Label Label49 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Loan Amount"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   85
      Top             =   8280
      Width           =   1155
   End
   Begin VB.Line Line15 
      X1              =   0
      X2              =   13200
      Y1              =   7920
      Y2              =   7920
   End
   Begin VB.Label Label48 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Factory Wages Basic (One Month Notice Pay)"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   84
      Top             =   7920
      Width           =   3945
   End
   Begin VB.Label Label47 
      BackStyle       =   0  'Transparent
      Caption         =   "Amount"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   10440
      TabIndex        =   83
      Top             =   7605
      Width           =   1335
   End
   Begin VB.Label Label46 
      BackStyle       =   0  'Transparent
      Caption         =   "Desription"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3000
      TabIndex        =   82
      Top             =   7600
      Width           =   1335
   End
   Begin VB.Label Label45 
      BackStyle       =   0  'Transparent
      Caption         =   "Sr No."
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   81
      Top             =   7600
      Width           =   735
   End
   Begin VB.Label Label44 
      BackStyle       =   0  'Transparent
      Caption         =   "DEBIT"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   80
      Top             =   7200
      Width           =   1455
   End
   Begin VB.Label Label42 
      BackStyle       =   0  'Transparent
      Caption         =   "DEBIT"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   79
      Top             =   12000
      Width           =   1455
   End
   Begin VB.Line Line14 
      X1              =   10080
      X2              =   10080
      Y1              =   3600
      Y2              =   7080
   End
   Begin VB.Line Line13 
      X1              =   8520
      X2              =   8520
      Y1              =   4320
      Y2              =   7080
   End
   Begin VB.Line Line12 
      X1              =   0
      X2              =   0
      Y1              =   3600
      Y2              =   7080
   End
   Begin VB.Line Line11 
      X1              =   720
      X2              =   720
      Y1              =   3600
      Y2              =   7080
   End
   Begin VB.Label lblAllowTot 
      BackStyle       =   0  'Transparent
      Caption         =   "0000000"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   10440
      TabIndex        =   76
      Top             =   6750
      Width           =   855
   End
   Begin VB.Label Label43 
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL              A   ="
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4200
      TabIndex        =   75
      Top             =   6750
      Width           =   2415
   End
   Begin VB.Line Line10 
      X1              =   -120
      X2              =   13080
      Y1              =   7080
      Y2              =   7080
   End
   Begin VB.Line Line9 
      X1              =   720
      X2              =   13920
      Y1              =   6720
      Y2              =   6720
   End
   Begin VB.Label Label41 
      BackStyle       =   0  'Transparent
      Caption         =   "5"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   74
      Top             =   6350
      Width           =   375
   End
   Begin VB.Line Line8 
      X1              =   720
      X2              =   13920
      Y1              =   6300
      Y2              =   6300
   End
   Begin VB.Label lblBonusYear 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00 00"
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
      Height          =   285
      Left            =   1680
      TabIndex        =   73
      Top             =   6350
      Width           =   510
   End
   Begin VB.Label Label40 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bonus :"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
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
      Top             =   6350
      Width           =   630
   End
   Begin VB.Label Label39 
      BackStyle       =   0  'Transparent
      Caption         =   "4"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   71
      Top             =   5950
      Width           =   375
   End
   Begin VB.Label Label37 
      BackStyle       =   0  'Transparent
      Caption         =   "3"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   70
      Top             =   5580
      Width           =   375
   End
   Begin VB.Line Line7 
      X1              =   720
      X2              =   13920
      Y1              =   5880
      Y2              =   5880
   End
   Begin VB.Label Label36 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Factory Wages Basic (One Month Notice Pay)"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   69
      Top             =   5950
      Width           =   3945
   End
   Begin VB.Label lblGrTot 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   10440
      TabIndex        =   68
      Top             =   5580
      Width           =   990
   End
   Begin VB.Label Label35 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Days X Year"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2760
      TabIndex        =   67
      Top             =   5580
      Width           =   1050
   End
   Begin VB.Label Label31 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Gratuity of :"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   66
      Top             =   5580
      Width           =   1020
   End
   Begin VB.Line Line6 
      X1              =   720
      X2              =   13920
      Y1              =   5520
      Y2              =   5520
   End
   Begin VB.Label lblPLAmt 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   10440
      TabIndex        =   65
      Top             =   5190
      Width           =   990
   End
   Begin VB.Label lblplYear 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0000"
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
      Height          =   285
      Left            =   4800
      TabIndex        =   64
      Top             =   5190
      Width           =   450
   End
   Begin VB.Label Label33 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Current Year :"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3480
      TabIndex        =   63
      Top             =   5190
      Width           =   1200
   End
   Begin VB.Label Label32 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Days + "
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2760
      TabIndex        =   62
      Top             =   5190
      Width           =   675
   End
   Begin VB.Label lblplDays 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0000"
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
      Height          =   285
      Left            =   7200
      TabIndex        =   61
      Top             =   5190
      Width           =   450
   End
   Begin VB.Label Label30 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Balance PL :"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   60
      Top             =   5190
      Width           =   1020
   End
   Begin VB.Line Line5 
      X1              =   720
      X2              =   13920
      Y1              =   5160
      Y2              =   5160
   End
   Begin VB.Label LblTot 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   10440
      TabIndex        =   59
      Top             =   4845
      Width           =   990
   End
   Begin VB.Label Label38 
      BackStyle       =   0  'Transparent
      Caption         =   "2"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   58
      Top             =   5190
      Width           =   375
   End
   Begin VB.Line Line1 
      X1              =   720
      X2              =   13920
      Y1              =   4800
      Y2              =   4800
   End
   Begin VB.Line Line4 
      X1              =   720
      X2              =   13920
      Y1              =   4320
      Y2              =   4320
   End
   Begin VB.Line Line3 
      X1              =   0
      X2              =   13200
      Y1              =   3960
      Y2              =   3960
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   13200
      Y1              =   3600
      Y2              =   3600
   End
   Begin VB.Label LblSubTot 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   8760
      TabIndex        =   57
      Top             =   4845
      Width           =   870
   End
   Begin VB.Label LblOther 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   7320
      TabIndex        =   56
      Top             =   4850
      Width           =   870
   End
   Begin VB.Label LblWA 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   6240
      TabIndex        =   55
      Top             =   4850
      Width           =   870
   End
   Begin VB.Label LblMedical 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   5280
      TabIndex        =   54
      Top             =   4845
      Width           =   870
   End
   Begin VB.Label lblConv 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   4080
      TabIndex        =   53
      Top             =   4850
      Width           =   870
   End
   Begin VB.Label lblHRA 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   3000
      TabIndex        =   52
      Top             =   4850
      Width           =   870
   End
   Begin VB.Label lblBasic1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   1920
      TabIndex        =   51
      Top             =   4850
      Width           =   870
   End
   Begin VB.Label lblpfBasic 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "00000000"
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
      Height          =   285
      Left            =   840
      TabIndex        =   50
      Top             =   4850
      Width           =   870
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "Total"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9000
      TabIndex        =   49
      Top             =   4440
      Width           =   735
   End
   Begin VB.Label Label28 
      BackStyle       =   0  'Transparent
      Caption         =   "LTA"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7440
      TabIndex        =   48
      Top             =   4440
      Width           =   735
   End
   Begin VB.Label Label27 
      BackStyle       =   0  'Transparent
      Caption         =   "WA"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6480
      TabIndex        =   47
      Top             =   4440
      Width           =   735
   End
   Begin VB.Label Label26 
      BackStyle       =   0  'Transparent
      Caption         =   "Medical"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5280
      TabIndex        =   46
      Top             =   4440
      Width           =   735
   End
   Begin VB.Label Label25 
      BackStyle       =   0  'Transparent
      Caption         =   "Conve."
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4200
      TabIndex        =   45
      Top             =   4440
      Width           =   735
   End
   Begin VB.Label Label24 
      BackStyle       =   0  'Transparent
      Caption         =   "HRA"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3120
      TabIndex        =   44
      Top             =   4440
      Width           =   735
   End
   Begin VB.Label Label23 
      BackStyle       =   0  'Transparent
      Caption         =   "Basic"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2040
      TabIndex        =   43
      Top             =   4440
      Width           =   735
   End
   Begin VB.Label Label22 
      BackStyle       =   0  'Transparent
      Caption         =   "PF Base Basic"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   840
      TabIndex        =   42
      Top             =   4320
      Width           =   735
   End
   Begin VB.Label LblDay 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Day"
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
      Height          =   285
      Left            =   6480
      TabIndex        =   41
      Top             =   4000
      Width           =   360
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Day :"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5880
      TabIndex        =   40
      Top             =   4000
      Width           =   495
   End
   Begin VB.Label lblYear 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Year"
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
      Height          =   285
      Left            =   5280
      TabIndex        =   39
      Top             =   4000
      Width           =   420
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Year :"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4680
      TabIndex        =   38
      Top             =   4000
      Width           =   495
   End
   Begin VB.Label lblMonth 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Month"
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
      Height          =   285
      Left            =   3720
      TabIndex        =   37
      Top             =   4000
      Width           =   720
   End
   Begin VB.Label Label19 
      BackStyle       =   0  'Transparent
      Caption         =   "Month :"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3000
      TabIndex        =   36
      Top             =   4000
      Width           =   735
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Current Month Salary"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   35
      Top             =   4000
      Width           =   1935
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "Amount"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   10440
      TabIndex        =   34
      Top             =   3600
      Width           =   1335
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Desription"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3000
      TabIndex        =   33
      Top             =   3600
      Width           =   1335
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   32
      Top             =   4440
      Width           =   375
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Sr No."
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   31
      Top             =   3600
      Width           =   735
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "CREDIT"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   3240
      Width           =   1455
   End
   Begin VB.Label lblDOL 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LEAVE DATE"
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
      Height          =   285
      Left            =   10080
      TabIndex        =   29
      Top             =   2520
      Width           =   1095
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Date of Leave :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8400
      TabIndex        =   28
      Top             =   2520
      Width           =   1575
   End
   Begin VB.Label lblDOJ 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "JOIN DATE"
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
      Height          =   285
      Left            =   1680
      TabIndex        =   27
      Top             =   2520
      Width           =   975
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Date of Join :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   2520
      Width           =   1335
   End
   Begin VB.Label lblGSalary 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "GROSS SALARY"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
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
      Height          =   285
      Left            =   10080
      TabIndex        =   25
      Top             =   2160
      Width           =   1365
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Gross Salary :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8400
      TabIndex        =   24
      Top             =   2160
      Width           =   1575
   End
   Begin VB.Label lblBasic 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "BASIC SALARY"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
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
      Height          =   285
      Left            =   5760
      TabIndex        =   23
      Top             =   2160
      Width           =   1245
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Basic Salary :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4200
      TabIndex        =   22
      Top             =   2160
      Width           =   1455
   End
   Begin VB.Label lblPost 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "POST"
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
      Height          =   285
      Left            =   1680
      TabIndex        =   21
      Top             =   2160
      Width           =   495
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Post :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Label lblDivision 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DIVISION"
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
      Height          =   285
      Left            =   10080
      TabIndex        =   19
      Top             =   1800
      Width           =   2505
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Division :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8400
      TabIndex        =   18
      Top             =   1800
      Width           =   975
   End
   Begin VB.Label LblDept 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DEPARTMENT"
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
      Height          =   285
      Left            =   5760
      TabIndex        =   17
      Top             =   1800
      Width           =   2460
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Department :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4200
      TabIndex        =   16
      Top             =   1800
      Width           =   1455
   End
   Begin VB.Label lblLocation 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LOCATION"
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
      Height          =   285
      Left            =   1680
      TabIndex        =   15
      Top             =   1800
      Width           =   2280
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Location :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label lblName 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EMPNAME"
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
      Height          =   285
      Left            =   1680
      TabIndex        =   13
      Top             =   1440
      Width           =   6495
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Name  :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label lblDate 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DATE"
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
      Height          =   285
      Left            =   10080
      TabIndex        =   11
      Top             =   1440
      Width           =   1335
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "DATE :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8400
      TabIndex        =   10
      Top             =   1440
      Width           =   735
   End
   Begin VB.Label lblEmpid 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "EMPID"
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
      Height          =   285
      Left            =   1680
      TabIndex        =   9
      Top             =   1080
      Width           =   600
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Erp No :-"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label lblcomp 
      BackStyle       =   0  'Transparent
      Caption         =   "Company"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   240
      Width           =   855
   End
   Begin VB.Label LblBranch 
      BackStyle       =   0  'Transparent
      Caption         =   "Branch"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6000
      TabIndex        =   6
      Top             =   240
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Employee Name"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   1455
   End
End
Attribute VB_Name = "FrmFNF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ICode As String, gKnack As String, gArt As String
Public PGroup As String, mRec As New ADODB.Recordset
Public msqlstrprint As String
Private Sub CmbBranch_LostFocus()
    Dim mRs As New ADODB.Recordset
    mRs.Open "Select EName+' '+EFName+' '+ESName as Name,Empid as Code From Employee Where Branch ='" + CmbBranch.text + "' And Status<>'W' Order By 1", cnndatabase, adOpenDynamic, adLockReadOnly
    CmbParty.Clear
    Do While mRs.EOF <> True
        CmbParty.AddItem mRs!Name + "-" + mRs!Code
        mRs.MoveNext
    Loop
    mRs.Close
End Sub

Private Sub CmbComp_LostFocus()
    Dim mRs As New ADODB.Recordset
mRs.Open "Select Code As Branch From " + mnTfatSet + ".dbo.TfatBranch Where compCode='" & Mid(CmbComp.text, 1, 3) & "' Order by Name+'-'+Code", cnndatabase, adOpenDynamic, adLockReadOnly
CmbBranch.Clear
Do While mRs.EOF <> True
    CmbBranch.AddItem mRs.Fields(0)
    mRs.MoveNext
Loop
mRs.Close
End Sub

 
Private Sub CmbParty_Click()
lblEmpid.Caption = FindValue("Select empid from Employee Where branch ='" + CmbBranch.text + "' And EName+' '+EFName+' '+ESName+'-'+empid = '" + CmbParty.text + "'")
End Sub

Private Sub cmdcancel_Click()
Unload Me
End Sub

Private Sub CmdGenerate_Click()
    Dim mStr As String
    
    If FindValue("Select Name From Sysobjects Where Name = 'Tmptable'") <> "" Then
        cnndatabase.Execute "Drop table TmpTable"
    End If
    If FindValue("Select Name From Sysobjects Where Name = 'Tmptable1'") <> "" Then
        cnndatabase.Execute "Drop table TmpTable1"
    End If
    
    lblEmpid.Caption = FindValue("Select empid from Employee Where branch ='" + CmbBranch.text + "' And EName+' '+EFName+' '+ESName+'-'+empid = '" + CmbParty.text + "'")

    Dim ABC As New ADODB.Recordset
    
    If FindValue("select isnull(empid,'') From EmpfullnFinal Where branch ='" + CmbBranch.text + "' And EMpid = '" + lblEmpid.Caption + "'") <> "" Then
        ABC.Open "Select * From EMpfullnFinal Where Branch = '" + CmbBranch.text + "' And Empid = '" + lblEmpid.Caption + "'", cnndatabase, adOpenDynamic, adLockReadOnly
        If ABC.EOF <> True Then
        With ABC
            lblEmpid.Caption = ABC!EmpID
            CmbBranch.text = ABC!Branch
            lblDate.Caption = ABC!EDate
            lblpfBasic = !ALLAMT1
            lblLocation.Caption = !Location
            LblDept.Caption = !Department
            lblDivision.Caption = !Division
            lblPost.Caption = !Post
            lblBasic.Caption = !BasicSalary
            lblBasic1.Caption = !ALLAMT1
            lblHRA.Caption = !AllAmt2
            txtOtherAmt.text = !Other
            lblConv.Caption = !AllAmt3
            LblMedical.Caption = !AllAmt4
            LblWA.Caption = !AllAmt5
            LblOther.Caption = !AllAmt6
            lblGSalary.Caption = !GrossSalary
            TxtCPL.text = !CPL
            txtPLBal.text = !BPL
            lblGYear.text = !GRYear
            lblGDays.text = !GRDays
            If Val(lblGYear.text) >= 5 Then
                lblGrTot.Caption = Round(Val(Val(mBasic) * 15 * Val(mdif1)) / 26, 0)
            Else
                lblGrTot.Caption = 0
            End If
            
            lblGTot.Caption = !NetSalary
            lblDOJ.Caption = !DOJ
            lblDOL.Caption = !DOl
            lblM.Caption = !Curr
            lblM.Visible = True
            lblplDays.Caption = !BalPL
            lblplYear.Caption = !PLYear
            lblPLAmt.Caption = !PLAMT
            'lblGDays.Caption = !GRDays
             
            txtFWEAmt.text = !FWA
            txtFWDAmt.text = !FWD
            If Val(txtFWDAmt.text) = 0 Then txtFWDAmt.Visible = False
            txtBonus.text = !Bonus
            lblAllowTot.Caption = !TotalAllow
            lblDTot.Caption = !TotalDed
            txtLoanAmt.text = !LoanAmt
            lblESIC.Caption = !ESIC
            lblPF.Caption = !PF
            LblPtax.Caption = !PROFTAX
            lblGTot.Caption = !FullAmt
            LblTot.Caption = !NetSalary
            LblSubTot.Caption = !NetSalary
            lblM.Visible = True
         End With
        Else
            lblEmpid.Caption = ""
            CmbBranch.text = ""
            lblDate.Caption = ""
            lblpfBasic = ""
            lblLocation.Caption = ""
            LblDept.Caption = ""
            lblDivision.Caption = ""
            lblPost.Caption = ""
            lblBasic.Caption = ""
            lblBasic1.Caption = ""
            lblHRA.Caption = ""
            lblConv.Caption = ""
            LblMedical.Caption = ""
            LblWA.Caption = ""
            LblOther.Caption = ""
            lblGSalary.Caption = ""
            lblGTot.Caption = ""
            lblDOJ.Caption = ""
            lblDOL.Caption = ""
            lblM.Caption = ""
            lblM.Visible = False
            lblplDays.Caption = ""
            lblplYear.Caption = ""
            lblPLAmt.Caption = ""
            lblGYear.text = ""
            lblGDays.text = ""
            lblGrTot.Caption = ""
            txtFWEAmt.text = ""
            txtFWDAmt.text = ""
            txtBonus.text = ""
            lblAllowTot.Caption = ""
            lblDTot.Caption = ""
            txtLoanAmt.text = ""
            lblESIC.Caption = ""
            lblPF.Caption = ""
            LblPtax.Caption = ""
            lblGTot.Caption = ""
            LblTot.Caption = ""
            LblSubTot.Caption = ""
        End If
        ABC.Close
    Else
    ABC.Open "Select Employee.Empid as Id,* from Employee left outer join AddonMas On Employee.Empid = AddonMas.Empid  Where Employee.Empid = '" + Right(CmbParty.text, 6) + "' And branch = '" + CmbBranch.text + "'", cnndatabase, adOpenDynamic, adLockReadOnly
    If ABC.EOF <> True Then
                Dim mparty As String
                 Dim mComp As String
                 mComp = Mid(CmbComp.text, 5, Len(CmbComp.text) - 1)
                 mparty = Left(CmbParty.text, Len(CmbParty.text) - 7)
                 
                 lblGSalary.Caption = ABC!Basic
                 
                 'lblBasic.Caption = Val(ABC!Basic) * 40 / 100
                 lblBasic.Caption = Val(ABC!Basic) * 50 / 100
                  
                 lblEmpid.Caption = ABC!ID
                 lblDate.Caption = Format(Now, "DD/MM/YYYY")
                 lblName.Caption = ABC!ename + " " + ABC!EFName + " " + ABC!ESName
                 lblLocation.Caption = ABC!F003
                 Dim mDepartment As String
                 mDepartment = FindValue("Select Dept From Dept where branch='" + CmbBranch.text + "' and Deptno ='" + ABC!Deptno + "'")
                 LblDept.Caption = mDepartment
                 Dim mdydiv As String
                 mdydiv = IIf(IsNull(ABC!F007) = True, "", ABC!F007)
                 lblDivision.Caption = mdydiv
                 Dim mPost As String
                 mPost = FindValue("Select Post From Post where branch='" + CmbBranch.text + "' and  Postno ='" + ABC!Postno + "'")
                 lblPost.Caption = mPost
                 'lblBasic.Caption = Abc!Basic
                 lblDOJ.Caption = Format(ABC!DOJ, "DD/MM/YYYY")
                 lblDOL.Caption = Format(ABC!DOl, "DD/MM/YYYY")
                 lblMonth.Caption = CStr(MonthName(Month(ABC!DOl)))
                 lblYear.Caption = CStr(Year(ABC!DOl))
                 'LblDay.Caption = CStr(Day(Abc!DOl) - 1)
                 LblDay.Caption = Val(txtDays.text)
                 Dim mTdays  As String
                 mTdays = Day(DateAdd("m", 1, ABC!DOl - Day(ABC!DOl) + 1) - 1)
                 Dim mRecordSet As New ADODB.Recordset
                 Dim LeaveDays As Double, Presentday As Double, PublicHoliday As Double
                 Dim WeekHoliday As Double, MonthDays As Double, absent As Double
                 Dim x As Integer
                 x = 1
                 lblM.Visible = False
                            LeaveDays = 0
                            Presentday = Val(Val(LblDay.Caption))
                            PublicHoliday = 0
                            WeekHoliday = 0
                            MonthDays = mTdays

                            absent = Val(MonthDays) - Val(Presentday)

                            mRecordSet.Open "Select * from EmpAllowDeduct where Branch ='" & CmbBranch.text & "' and Type=1 And Empid ='" + ABC!ID + "' order by Code", cnndatabase, adOpenKeyset, adLockReadOnly
                            Dim mTotalAllow As Double
                            mTotalAllow = 0
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    Dim mEq As String
                                    mEq = mRecordSet!Equation
                                    If InStr(1, UCase(mEq), "LEAVEDAYS") <> 0 Then
                                        mEq = Replace(UCase(mEq), "LEAVEDAYS", LeaveDays)
                                    End If
                                    If InStr(1, UCase(mEq), "PRESENTDAY") <> 0 Then
                                        mEq = Replace(UCase(mEq), "PRESENTDAY", Presentday)
                                    End If
                                    If InStr(1, UCase(mEq), "PUBLICHOLIDAY") <> 0 Then
                                        mEq = Replace(UCase(mEq), "PUBLICHOLIDAY", PublicHoliday)
                                    End If
                                    If InStr(1, UCase(mEq), "WEEKHOLIDAY") <> 0 Then
                                        mEq = Replace(UCase(mEq), "WEEKHOLIDAY", WeekHoliday)
                                    End If
                                    If InStr(1, UCase(mEq), "HOLIDAYS") <> 0 Then
                                        mEq = Replace(UCase(mEq), "HOLIDAYS", 0)
                                    End If
                                    If InStr(1, UCase(mEq), "MONTHDAYS") <> 0 Then
                                        mEq = Replace(UCase(mEq), "MONTHDAYS", MonthDays)
                                    End If
                                    If InStr(1, UCase(mEq), "BASIC") <> 0 Then
                                        mEq = Replace(UCase(mEq), "BASIC", ABC!Basic)
                                    End If

                                    If InStr(1, UCase(mEq), "V1") <> 0 Then
                                        mEq = Replace(UCase(mEq), "V1", 0)
                                    End If

                                    If InStr(1, UCase(mEq), "-V4") <> 0 Then
                                        mEq = Replace(UCase(mEq), "-V4", 0)
                                    End If
                                    'Dim mBasic As Double
                                    Dim mAmt As Double

                                    mAmt = FindValue("Select " + mEq + "")
                                    
                                    If x = 1 Then
                                        lblpfBasic.Caption = IIf(mAmt > 15000, 15000, mAmt)
                                        mBasic = mAmt
                                        mTotalAllow = mTotalAllow + Val(mAmt)
                                        lblBasic1.Caption = Format(Round(mAmt, 0), "########")
                                    ElseIf x = 2 Then
                                        lblHRA.Caption = Format(Round(mAmt, 0), "########")
                                         mTotalAllow = mTotalAllow + Val(mAmt)
                                    ElseIf x = 3 Then
                                        lblConv.Caption = Format(Round(mAmt, 0), "########")
                                         mTotalAllow = mTotalAllow + Val(mAmt)
                                    ElseIf x = 5 Then
                                        LblMedical.Caption = Format(Round(mAmt, 0), "########")
                                         mTotalAllow = mTotalAllow + Val(mAmt)
                                    ElseIf x = 6 Then
                                        LblWA.Caption = Format(Round(mAmt, 0), "########")
                                         mTotalAllow = mTotalAllow + Val(mAmt)
                                    ElseIf x = 7 Then
                                        LblOther.Caption = Format(Round(mAmt, 0), "########")
                                         mTotalAllow = mTotalAllow + Val(mAmt)
                                    End If
                                    x = x + 1
                                    mRecordSet.MoveNext
                        Loop
                 End If
                 mRecordSet.Close

                 Dim mPfAmtEmp As Double, mPFAmtComp As Double
                 Dim mTotalDed As Double
                 mTotalDed = 0
                 mRecordSet.Open "Select * from " + mnTfatSet + ".dbo.TfatCompInfo", cnndatabase, adOpenDynamic, adLockReadOnly
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If mBasic > mRecordSet.Fields("PfUpLimit") Then
                                        mPfAmtEmp = 1800
                                        mPFAmtComp = 1800
                                    Else
                                        mPfAmtEmp = Round(mBasic * Val(mRecordSet.Fields("PfEmp")) / 100, 2)
                                        mPFAmtComp = Round(mBasic * Val(mRecordSet.Fields("PfComp")) / 100, 2)
                                    End If
                                    mTotalDed = mTotalDed + Val(mPfAmtEmp)
                                    mRecordSet.MoveNext
                                Loop
                            End If
                mRecordSet.Close
                If FindValue("Select Isnull(PfAppl,0) From Employee Where Empid = " & ABC!ID & " And Branch = '" + CmbBranch.text + "'") = "1" Then
                    lblPF.Caption = Format(Round(mPfAmtEmp, 0), "########")
                Else
                    lblPF.Caption = 0
                End If
                Dim mEmp As Double, mESICComp As Double
                mRecordSet.Open "Select * from " + mnTfatSet + ".dbo.TfatCompInfo", cnndatabase, adOpenDynamic, adLockReadOnly
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If Val(lblGSalary.Caption) <= mRecordSet.Fields("ESICLow") Then
                                        mESICEmp = Val(mTotalAllow) * Val(mRecordSet.Fields("ESICEmp")) / 100
                                        mESICComp = Val(mTotalAllow) * Val(mRecordSet.Fields("ESICComp")) / 100
                                        mTotalDed = mTotalDed + Val(mESICEmp)
                                    End If
                                    mRecordSet.MoveNext
                                Loop
                            End If
                mRecordSet.Close


                If FindValue("Select Isnull(ESICAppl,0) From Employee Where Empid = " & ABC!ID & " And Branch = '" + CmbBranch.text + "'") = "1" Then
                    lblESIC.Caption = Format(Round(mESICEmp, 0), "########")
                Else
                    lblESIC.Caption = ""
                End If
                Dim mNetsalary As Double
                Dim mPTax As Double
                mRecordSet.Open "Select * from PfMaster Where Branch = '" + CmbBranch.text + "' And Statecode = '025' Order By Pfcode", cnndatabase, adOpenDynamic, adLockReadOnly
                        If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If mTotalAllow <= mRecordSet.Fields("HighPf") And mTotalAllow >= mRecordSet.Fields("LowPf") Then
                                        mPTax = mRecordSet.Fields("ProfAmt")
                                        mTotalDed = mTotalDed + Val(mPTax)
                                    End If

                                    mRecordSet.MoveNext
                                Loop
                        End If
                mRecordSet.Close

                If FindValue("Select Isnull(ProfAppl,0) From Employee Where Empid = " & ABC!ID & " And Branch = '" + CmbBranch.text + "'") = "1" Then
                    LblPtax.Caption = Format(Round(mPTax, 0), "########")
                Else
                    LblPtax.Caption = ""
                End If

                mNetsalary = Val(mTotalAllow) - Val(mTotalDed)
                
                lblESICMon.Caption = CStr(Left(MonthName(Month(ABC!DOl)), 3) + "-" + CStr(Year(ABC!DOl)))
                lblEsicGross.Caption = CStr(mTotalAllow)

                 Dim mPl As String
                 mPl = FindValue("Select balance From Employeeleave where branch = '" + CmbBranch.text + "' And Leave='PL' And empid = '" + ABC!ID + "' Order By fromdate desc")
                 txtPLBal.text = mPl
                 lblplYear.Caption = Year(ABC!DOl)
                 
                 lblPLAmt.Caption = Val(Val(ABC!Basic) / Val(30)) * Val(mPl)

                 Dim mDif As String, mdif2 As String
                 mDif = DateDiff("d", Format(ABC!DOJ, "DD/MM/YYYY"), Format(ABC!DOl, "DD/MM/YYYY"))
                 If mDif >= 365 Then
                    mdif1 = Round(mDif / 365, 2)
                    If InStr("1", mdif1, ".") Then
                        mdif2 = Left(mdif1, InStr("1", mdif1, "."))
                        mdif2 = Replace(mdif1, mdif2, "")
                        mdif2 = Replace(mdif2, ".", "")
                        lblGDays.text = mdif2
                    Else
                        lblGDays.text = mDif
                    End If
                 Else
                    lblGDays.text = mDif
                 End If

                 If Val(mDif / 365) > 1 Then
                    mdif1 = Replace(Left(mdif1, InStr("1", mdif1, ".")), ".", "")
                    lblGYear.text = mdif1
                 Else
                    lblGYear.text = 0
                 End If

                txtBonus.text = 0
                txtFWDAmt.text = 0
                txtLoanAmt.text = 0
                txtFWEAmt.text = 0
                'txtFWDAmt.text = Val(lblBasic.Caption)
                'txtFWDAmt.text = Val(lblGSalary.Caption) * 3
                txtFWDAmt_Change
                
                 If Val(lblGYear.text) >= 5 Then
                    lblGrTot.Caption = Round(Val(Val(lblBasic.Caption) * 15 * Val(mdif1)) / 26, 0)
                 Else
                    lblGrTot.Caption = 0
                 End If
                 lblBonusYear.Caption = CStr(Right(Year(ABC!DOl), 2) - 1) + "-" + CStr(Right(Year(ABC!DOl), 2))
                 lblPfmon.Caption = CStr(MonthName(Month(ABC!DOl)) + "-" + CStr(Year(ABC!DOl)))
                 
                 LblSubTot.Caption = Val(lblBasic1.Caption) + Val(lblHRA.Caption) + Val(LblMedical.Caption) + Val(LblWA.Caption) + Val(lblConv.Caption) + Val(LblOther.Caption)
                 LblTot.Caption = Val(LblSubTot.Caption)
                 Gettot
    End If
    ABC.Close
    End If
    Gettot
End Sub

Private Sub cmdPrint_Click()
    cmdSave.Enabled = False
    printdoc1.gnTfatSet = mnTfatSet
    printdoc1.getdesigndata "EmpFNF"
    printdoc1.Top = (Me.Height - printdoc1.Height) / 2
    printdoc1.Left = (Me.Width - printdoc1.Width) / 2
    printdoc1.Visible = True

'     Dim mstr As String
'
'    Dim Abc As New ADODB.Recordset
'    Abc.Open "Select * From EMpfullnFinal Where Branch = '" + CmbBranch.Text + "' And Empid = '" + lblEmpid.Caption + "'", cnndatabase, adOpenDynamic, adLockReadOnly
'    If Abc.EOF <> True Then
'
'                 Dim OExcel As Excel.Application
'                 Dim oBook As Workbook
'                 Dim oSheet As Worksheet
'                 Dim SqlString As String
'                 Set OExcel = CreateObject("Excel.Application")
'                 OExcel.Visible = True
'                 Set oBook = OExcel.Workbooks.Add
'            Dim a As Integer
'            For a = 1 To 2
'                 Set oSheet = oBook.Worksheets(a)
'                 oSheet.Activate
'                 Dim mComp As String
'                 mComp = Mid(CmbComp.Text, 5, Len(CmbComp.Text) - 1)
'                 oSheet.Cells(2, 1) = UCase(mComp)
'                 oSheet.Cells(2, 1).Font.Size = 15
'                 oSheet.Cells(2, 1).Font.Bold = True
'                 oSheet.Cells(2, 1).HorizontalAlignment = xlLeft
'                 Dim mparty As String
'                 mparty = Left(CmbParty.Text, Len(CmbParty.Text) - 7)
'
'                 oSheet.Cells(2, 5) = "Employee Statement Of Full And Final Account "
'                 If a = 1 Then
'                 oSheet.Cells(1, 9) = "    (Account Copy)"
'                 Else
'                 oSheet.Cells(1, 9) = "         (Office Copy)"
'                 End If
'                 oSheet.Cells(2, 5).Font.Size = 11
'                 oSheet.Cells(2, 5).Font.Bold = True
'
'                 oSheet.Cells(2, 5).HorizontalAlignment = xlLeft
'
'                 oSheet.Cells(7, 1) = "ERP NO :-"
'                 oSheet.Cells(7, 1).Font.Size = 11
'                 oSheet.Cells(7, 1).Font.Bold = False
'                 oSheet.Cells(7, 3) = Abc!EmpID
'                 oSheet.Cells(7, 3).Font.Size = 11
'                 oSheet.Cells(7, 3).Font.Bold = False
'                 oSheet.Cells(7, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(7, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(7, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(7, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(7, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(7, 8) = "Date :-"
'                 oSheet.Cells(7, 8).Font.Size = 11
'                 oSheet.Cells(7, 8).Font.Bold = False
'
'                 oSheet.Cells(7, 10) = Format(Now, "DD-MMM-YYYY")
'                 oSheet.Cells(7, 10).Font.Size = 11
'                 oSheet.Cells(7, 10).Font.Bold = False
'                 oSheet.Cells(7, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(9, 1) = "NAME :-"
'                 oSheet.Cells(9, 1).Font.Size = 11
'                 oSheet.Cells(9, 1).Font.Bold = False
'                 oSheet.Cells(9, 3) = CmbParty.Text
'                 oSheet.Cells(9, 3).Font.Size = 11
'                 oSheet.Cells(9, 3).Font.Bold = False
'                 oSheet.Cells(9, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(9, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(9, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(9, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(9, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(9, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(9, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(9, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'
'                 oSheet.Cells(11, 1) = "Location :-"
'                 oSheet.Cells(11, 1).Font.Size = 11
'                 oSheet.Cells(11, 1).Font.Bold = False
'                 oSheet.Cells(11, 3) = Abc!Location
'                 oSheet.Cells(11, 3).Font.Size = 11
'                 oSheet.Cells(11, 3).Font.Bold = False
'                 oSheet.Cells(11, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(11, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(11, 5) = "Department :-"
'                 oSheet.Cells(11, 5).Font.Size = 11
'                 oSheet.Cells(11, 5).Font.Bold = False
'                 oSheet.Cells(11, 5).HorizontalAlignment = xlLeft
'                 oSheet.Cells(11, 6).HorizontalAlignment = xlLeft
'
'                 oSheet.Cells(11, 6) = Abc!Department
'                 oSheet.Cells(11, 6).Font.Size = 11
'                 oSheet.Cells(11, 6).Font.Bold = False
'                 oSheet.Cells(11, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(11, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(11, 8) = "Division :-"
'                 oSheet.Cells(11, 8).Font.Size = 11
'                 oSheet.Cells(11, 8).Font.Bold = False
'
'                 oSheet.Cells(11, 10) = Abc!Division
'                 oSheet.Cells(11, 10).WrapText = True
'                 oSheet.Cells(11, 10).HorizontalAlignment = xlRight
'
'                 oSheet.Range("I11:J11").Select
'                 Selection.Merge
'
'                 oSheet.Cells(11, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(11, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(11, 10).Font.Size = 11
'                 oSheet.Cells(11, 10).Font.Bold = False
'                 oSheet.Cells(11, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(11, 8).HorizontalAlignment = xlLeft
'                 oSheet.Cells(11, 10).HorizontalAlignment = xlLeft
'
'
'                 oSheet.Cells(13, 1) = "Post :-"
'                 oSheet.Cells(13, 1).Font.Size = 11
'                 oSheet.Cells(13, 1).Font.Bold = False
'                 oSheet.Cells(13, 3) = Abc!Post
'                 oSheet.Cells(13, 3).Font.Size = 11
'                 oSheet.Cells(13, 3).Font.Bold = False
'                 oSheet.Cells(13, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(13, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(13, 5) = "Basic Salary :-"
'                 oSheet.Cells(13, 5).Font.Size = 11
'                 oSheet.Cells(13, 5).Font.Bold = False
'
'                 oSheet.Cells(13, 6) = Abc!Grosssalary * 40 / 100
'
'                 oSheet.Cells(13, 6).Font.Size = 11
'                 oSheet.Cells(13, 6).Font.Bold = False
'                 oSheet.Cells(13, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(13, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(13, 8) = "Gross Salary :-"
'                 oSheet.Cells(13, 8).Font.Size = 11
'                 oSheet.Cells(13, 8).Font.Bold = False
'                 oSheet.Cells(13, 10) = Abc!Grosssalary
'                 oSheet.Cells(13, 10).Font.Size = 11
'                 oSheet.Cells(13, 10).Font.Bold = False
'                 oSheet.Cells(13, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(13, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(15, 1) = "Date of Joining :-"
'                 oSheet.Cells(15, 1).Font.Size = 11
'                 oSheet.Cells(15, 1).Font.Bold = False
'                 oSheet.Cells(15, 3) = Format(Abc!DOJ, "DD-MMM-YYYY")
'                 oSheet.Cells(15, 3).Font.Size = 11
'                 oSheet.Cells(15, 3).Font.Bold = False
'                 oSheet.Cells(15, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(15, 8) = "Date of Leaving :-"
'                 oSheet.Cells(15, 8).Font.Size = 11
'                 oSheet.Cells(15, 8).Font.Bold = False
'                 oSheet.Cells(15, 10) = Format(Abc!DOl, "DD-MMM-YYYY")
'                 oSheet.Cells(15, 10).Font.Size = 11
'                 oSheet.Cells(15, 10).Font.Bold = False
'                 oSheet.Cells(15, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Columns("A").ColumnWidth = 5
'                 oSheet.Columns("B").ColumnWidth = 9.57
'                 oSheet.Columns("C").ColumnWidth = 10.57
'                 oSheet.Columns("D").ColumnWidth = 11.57
'                 oSheet.Columns("E").ColumnWidth = 12.86
'                 oSheet.Columns("F").ColumnWidth = 11.14
'                 oSheet.Columns("G").ColumnWidth = 10.71
'                 oSheet.Columns("H").ColumnWidth = 11.86
'                 oSheet.Columns("I").ColumnWidth = 6.14
'                 oSheet.Columns("J").ColumnWidth = 8.71
'                 'oSheet.Columns("K").ColumnWidth = 10.71
'                 oSheet.Rows("11").RowHeight = 31.5
'                 'oSheet.Rows("6").RowHeight = 0
'                 oSheet.PageSetup.LeftMargin = 0.35
'                 oSheet.PageSetup.RightMargin = 0.13
'                 oSheet.PageSetup.HeaderMargin = 0.54
'                 oSheet.PageSetup.CenterHorizontally = True
'
'                 oSheet.Cells(17, 1) = "CREDIT"
'                 oSheet.Cells(17, 1).Font.Size = 11
'                 oSheet.Cells(17, 1).Font.Bold = True
'
'                 oSheet.Cells(18, 1) = "Sr No."
'                 oSheet.Cells(19, 1) = "1"
'
'                 oSheet.Range("A19:A21").Select
'                 Selection.Merge
'
'                 oSheet.Cells(18, 1).HorizontalAlignment = xlCenter
'                 oSheet.Cells(18, 1).VerticalAlignment = xlCenter
'                 oSheet.Cells(18, 2) = "Desription"
'                 oSheet.Cells(18, 2).HorizontalAlignment = xlCenter
'                 oSheet.Cells(18, 2).VerticalAlignment = xlCenter
'
'                 oSheet.Cells(18, 10) = "Amount"
'                 oSheet.Cells(18, 10).HorizontalAlignment = xlCenter
'                 oSheet.Cells(18, 10).VerticalAlignment = xlCenter
'
'                 oSheet.Cells(19, 2) = "Current Month Salary"
'                 oSheet.Cells(19, 4) = "Month :- " + CStr(MonthName(Month(Abc!DOl)))
'                 oSheet.Cells(19, 2).HorizontalAlignment = xlLeft
'                 oSheet.Cells(19, 4).HorizontalAlignment = xlLeft
'                 oSheet.Cells(19, 6) = "Year :- " + CStr(Year(Abc!DOl))
'                 oSheet.Cells(19, 7) = "Day :- " + CStr((Abc!Days))
'                 oSheet.Cells(19, 6).HorizontalAlignment = xlLeft
'                 oSheet.Cells(19, 7).HorizontalAlignment = xlLeft
'
'
'                 oSheet.Cells(20, 2) = "PF Base Basic"
'                 oSheet.Cells(20, 2).WrapText = True
'                 oSheet.Cells(20, 3) = "Basic"
'                 oSheet.Cells(20, 4) = "H.R.A."
'                 oSheet.Cells(20, 5) = "Conve."
'                 oSheet.Cells(20, 6) = "Medical"
'                 oSheet.Cells(20, 7) = "WA"
'                 oSheet.Cells(20, 8) = "Others"
'                 oSheet.Cells(20, 9) = "Total"
'
'                   Dim mTdays  As String
'                 mTdays = Day(DateAdd("m", 1, Now - Day(Now) + 1) - 1)
'                 Dim mRecordSet As New ADODB.Recordset
'                 'oSheet.Cells(13, 6) = Abc!Allamt1
'                 oSheet.Cells(21, 2) = Format(Round(Abc!Allamt1, 0), "########")
'                 oSheet.Cells(21, 3) = Format(Round(Abc!Allamt1, 0), "########")
'                 oSheet.Cells(21, 4) = Format(Round(Abc!AllAmt2, 0), "########")
'                 oSheet.Cells(21, 5) = Format(Round(Abc!AllAmt3, 0), "########")
'                 oSheet.Cells(21, 6) = Format(Round(Abc!AllAmt4, 0), "########")
'                 oSheet.Cells(21, 7) = Format(Round(Abc!AllAmt5, 0), "########")
'                 oSheet.Cells(21, 8) = Format(Round(Abc!AllAmt6, 0), "########")
'
'                 oSheet.Cells(21, 9).Formula = "=Sum(C21:H21)"
'                 oSheet.Cells(21, 10).Formula = "=Sum(C21:H21)"
'
'                 oSheet.Cells(34, 10) = Format(Round(Abc!PF, 0), "########")
'
'                 oSheet.Cells(33, 10) = Format(Round(Abc!ESIC, 0), "########")
'
'
'                oSheet.Cells(35, 10) = Format(Round(Abc!PROFTAX, 0), "########")
'                          Dim mNetsalary As String
'                mNetsalary = Val(Abc!NetSalary) - (Val(Abc!PF) + Val(Abc!PROFTAX) + Val(Abc!ESIC))
'                oSheet.Cells(33, 2) = "ESIC "
'
'
'                 oSheet.Range("A18:J18").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("A18:J18").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("A18:J18").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("A18:J18").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("A20:A20").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("A20:A20").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("A20:A20").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("A20:A20").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("B20:B20").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("B20:B20").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("B20:B20").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("B20:B20").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("C20:C20").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("C20:C20").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("C20:C20").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("C20:C20").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("D20:D20").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("D20:D20").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("D20:D20").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("D20:D20").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("E20:E20").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("E20:E20").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("E20:E20").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("E20:E20").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("F20:F20").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("F20:F20").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("F20:F20").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("F20:F20").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("G20:G20").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("G20:G20").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("G20:G20").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("G20:G20").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("H20:H20").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("H20:H20").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("H20:H20").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("H20:H20").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("I20:I20").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("I20:I20").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("I20:I20").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("I20:I20").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("J20:J20").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("J20:J20").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("J20:J20").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("J20:J20").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'
'                 oSheet.Range("A21:A21").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("A21:A21").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("A21:A21").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("A21:A21").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("B21:B21").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("B21:B21").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("B21:B21").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("B21:B21").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("C21:C21").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("C21:C21").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("C21:C21").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("C21:C21").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("D21:D21").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("D21:D21").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("D21:D21").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("D21:D21").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("E21:E21").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("E21:E21").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("E21:E21").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("E21:E21").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("F21:F21").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("F21:F21").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("F21:F21").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("F21:F21").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("G21:G21").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("G21:G21").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("G21:G21").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("G21:G21").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("H21:H21").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("H21:H21").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("H21:H21").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("H21:H21").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("I21:I21").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("I21:I21").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("I21:I21").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("I21:I21").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Range("J21:J21").Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Range("J21:J21").Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Range("J21:J21").Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("J21:J21").Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'
'
'                 oSheet.Cells(19, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(19, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(19, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(19, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(18, 2).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(19, 2).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(20, 2).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(21, 2).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(18, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(19, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(20, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(21, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'
'                 oSheet.Cells(19, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(19, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(19, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(19, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Cells(19, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(19, 9).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(19, 9).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(19, 9).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(22, 1) = "2"
'                 oSheet.Cells(22, 2) = "Balance PL"
'                 oSheet.Cells(22, 3) = Abc!BPL
'                 oSheet.Cells(22, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 4) = "Days"
'                 oSheet.Cells(22, 5) = ""
'                 oSheet.Cells(22, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 6) = "Current Year :"
'                 oSheet.Cells(22, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 7) = Abc!CPL
'                 oSheet.Cells(22, 8) = "Total = "
'                 oSheet.Cells(22, 9) = CStr(Abc!BalPL)
'                 oSheet.Cells(22, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(22, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(22, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'
'
'                 oSheet.Cells(22, 10).Formula = Val(Abc!PLAMT)
'                 oSheet.Cells(22, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(22, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(22, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(23, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(23, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(23, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(23, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(23, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(23, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(24, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(24, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(24, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(24, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(24, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(24, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(25, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(25, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(25, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(25, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(25, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(25, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(36, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(36, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(36, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(26, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(26, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(26, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(26, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(22, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(22, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(23, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(24, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(24, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(25, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(25, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(26, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(26, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(26, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(26, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(26, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(26, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(26, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(26, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(26, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(26, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(23, 1) = "3"
'                 oSheet.Cells(23, 2) = "Gratuity of"
'                 oSheet.Cells(23, 3) = Abc!GRDays
'
'                 oSheet.Cells(23, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 4) = "Days X Year"
'
'                 oSheet.Cells(23, 5) = Abc!GRYear
'
'                 oSheet.Cells(23, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 6) = "="
'                 oSheet.Cells(23, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(23, 8) = "Days"
'                 oSheet.Cells(23, 10) = Val(Abc!GRAmt)
'
'                 oSheet.Cells(24, 1) = "4"
'                 oSheet.Cells(24, 2) = "Factory Wages Basic (One Month Notice Pay)"
'                 oSheet.Cells(25, 1) = "5"
'                 oSheet.Cells(25, 2) = "Bonus"
'                 oSheet.Cells(25, 3) = CStr(Right(Year(Abc!DOl), 2) - 1) + "-" + CStr(Right(Year(Abc!DOl), 2))
'                 oSheet.Cells(25, 10) = Abc!Bonus
'
'                 oSheet.Cells(26, 1) = "TOTAL                        A = "
'                 oSheet.Cells(26, 1).Font.Size = 11
'                 oSheet.Cells(26, 1).Font.Bold = True
'                 oSheet.Cells(26, 1).HorizontalAlignment = xlCenter
'
'                 oSheet.Range("A26:I26").Select
'                 Selection.Merge
'                 oSheet.Range("B18:H18").Select
'                 Selection.Merge
'
'                 oSheet.Cells(28, 1) = "DEBIT"
'                 oSheet.Cells(28, 1).Font.Bold = True
'
'                 oSheet.Cells(29, 1) = "Sr No."
'                 oSheet.Cells(29, 2) = "Description"
'                 oSheet.Cells(29, 1).HorizontalAlignment = xlCenter
'                 oSheet.Cells(29, 1).VerticalAlignment = xlCenter
'                 oSheet.Cells(30, 1) = "1"
'                 oSheet.Cells(30, 2) = "Factory Wages Basic (One Month Notice Pay)"
'                 oSheet.Cells(31, 1) = "2"
'                 oSheet.Cells(31, 2) = "Loan Amount"
'                 oSheet.Cells(32, 1) = "3"
'                 oSheet.Cells(30, 10) = Abc!FWD
'                 oSheet.Cells(24, 10) = Abc!FWA
'                 oSheet.Cells(31, 10) = Abc!LoanAmt
'                 oSheet.Cells(32, 2) = "Other Amount"
'                 oSheet.Cells(32, 10) = Abc!Other
'
'                 oSheet.Cells(30, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(36, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(31, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(32, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(33, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(34, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(28, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(28, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(28, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(28, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(28, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(28, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(28, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(28, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(28, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(28, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(29, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(36, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(36, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(37, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'
'                 oSheet.Cells(29, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(29, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(29, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(29, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(29, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(29, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(29, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'
'                 oSheet.Cells(30, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(30, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(30, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(30, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(30, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(30, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(30, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'
'                 oSheet.Cells(31, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(31, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(31, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(31, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(31, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(31, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(31, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(32, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(32, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(32, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(32, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(32, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(32, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(32, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'
'                 oSheet.Cells(33, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(33, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(33, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(33, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(33, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(33, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(33, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'
'                 oSheet.Cells(34, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(34, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(34, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(34, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(34, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(34, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(34, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'
'                 oSheet.Cells(35, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(35, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(35, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(35, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(35, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(35, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(35, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(35, 1) = "6"
'                 oSheet.Cells(35, 2) = "Professional Tax"
'
'                 oSheet.Cells(36, 1) = "TOTAL                        B = "
'                 oSheet.Cells(36, 1).Font.Size = 11
'                 oSheet.Cells(36, 1).Font.Bold = True
'                 oSheet.Cells(36, 1).HorizontalAlignment = xlCenter
'                 oSheet.Range("A36:I36").Select
'                 Selection.Merge
'
'                 oSheet.Cells(37, 1) = "Factory Wages Basic / Payable"
'                 oSheet.Cells(37, 10) = Abc!FWD
'                 oSheet.Cells(37, 6) = "Final Amount = (A-B) "
'                 oSheet.Cells(37, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(37, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(37, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
'                 oSheet.Range("A37:E37").Select
'                 Selection.Merge
'
'                 oSheet.Range("F37:I37").Select
'                 Selection.Merge
'
'                 oSheet.Cells(37, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 5).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(37, 5).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(37, 5).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(37, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 oSheet.Cells(37, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 oSheet.Cells(37, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
'                 oSheet.Cells(37, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
'
'                 oSheet.Cells(34, 1) = "5"
'                 oSheet.Cells(34, 2) = "PF : 12% of PF Basic " + CStr(MonthName(Month(Abc!DOl)) + "-" + CStr(Year(Abc!DOl)))
'
'                 oSheet.Cells(38, 1) = "Above statement & amount is accepted to receiver "
'
'
'
'                 oSheet.Cells(42, 1) = "_______________"
'                 oSheet.Cells(42, 3) = "            _______________"
'                 oSheet.Cells(42, 5) = "              _______________"
'                 oSheet.Cells(42, 7) = "_______________"
'                 oSheet.Cells(42, 9) = "_______________"
'
'                 oSheet.Cells(43, 1) = "   Prepared By"
'                 oSheet.Cells(43, 3) = "                 Manager "
'                 oSheet.Cells(43, 5) = "                  Gen. Manager"
'                 oSheet.Cells(43, 7) = "        Director"
'                 oSheet.Cells(43, 9) = "Receiver Sign"
'
'                 oSheet.Cells(44, 1) = "    (P. & A.)"
'                 oSheet.Cells(44, 3) = "                (P. & A.)"
'                 oSheet.Cells(44, 7) = "          Comm."
'
''                Dim Pic  As Object
''
''                Set Pic = oSheet.Pictures.Insert("C:\Suraj.Jpg")
''                With Pic
''                    .Top = oSheet.Cells(1, 1).Top
''                    .Left = oSheet.Cells(1, 1).Left
''                    '.Zoom = 10
''                End With
'''
'                 'oSheet.Range("B25:I25").Select
'                 'Selection.Merge
''
'
'                 With oSheet.Range("A1:J1")
'                     .Borders(xlEdgeTop).LineStyle = xlContinuous
'                 End With
'                 With oSheet.Range("A46:J46")
'                     .Borders(xlEdgeBottom).LineStyle = xlContinuous
'                 End With
'                 With oSheet.Range("A1:A46")
'                     .Borders(xlEdgeLeft).LineStyle = xlContinuous
'                 End With
'                 With oSheet.Range("J1:J46")
'                     .Borders(xlEdgeRight).LineStyle = xlContinuous
'                 End With
'
'                 oSheet.Cells(29, 10) = "Amount"
'                 oSheet.Cells(29, 10).HorizontalAlignment = xlCenter
'                 oSheet.Cells(29, 10).VerticalAlignment = xlCenter
'                 oSheet.Cells(26, 10) = "=SUM(J21:J25)"
'
'                 oSheet.Cells(36, 10) = "=SUM(J30:J35)"
'                 oSheet.Cells(37, 10) = "=SUM(J26-J36)"
'                 oSheet.Cells(33, 1) = "4"
'
'                 OExcel.CutCopyMode = False
'                 oSheet.Range("A1:L1").Locked = False
'                 oSheet.Protect ("Suraj123")
'                 oSheet.EnableSelection = xlNoSelection
'                 oSheet.PageSetup.Zoom = 95
'           Next
'
''                 oBook.SaveAs "C:\My File.xls"
''                 oBook.Close SaveChanges:=False
''                 Set oBook = Nothing
''                 OExcel.Quit
''                 MsgBox "File saved, Please check C:\My file.xls"
'    Set OExcel = Nothing
'    Set oBook = Nothing
'    Set oSheet = Nothing
'    Unload Me
'    End If
'    Abc.Close
'    MsgBox "Data tranfer Complete", vbOKOnly + vbInformation
End Sub

Private Sub cmdSave_Click()
    If Val(lblGTot.Caption) = 0 Then Exit Sub
    
    If FindValue("select Empid from EmpfullnFinal Where Branch = '" + CmbBranch.text + "' And EMpid ='" + lblEmpid.Caption + "'") <> "" Then
        cnndatabase.Execute "Delete From EmpFullnFinal Where Branch = '" + CmbBranch.text + "' And EMpid ='" + lblEmpid.Caption + "'"
    End If
        Dim mRs As New ADODB.Recordset
        OpenRsAdd mRs, "EmpFullnFinal", ""
        With mRs
            .AddNew
            NullValueChange mRs
            !EmpID = lblEmpid.Caption
            !Branch = CmbBranch.text
            !EDate = Format(lblDate.Caption, "DD-MMM-YYYY")
            !Location = lblLocation.Caption
            !Department = LblDept.Caption
            !Division = lblDivision.Caption
            !Post = lblPost.Caption
            !BasicSalary = lblBasic.Caption
            !ALLAMT1 = Val(lblBasic1.Caption)
            !AllAmt2 = Val(lblHRA.Caption)
            !AllAmt3 = Val(lblConv.Caption)
            !AllAmt4 = Val(LblMedical.Caption)
            !AllAmt5 = Val(LblWA.Caption)
            !AllAmt6 = Val(LblOther.Caption)
            !Other = Val(txtOtherAmt.text)
            !GrossSalary = Val(lblGSalary.Caption)
            !NetSalary = Val(lblGTot.Caption)
            !DOJ = Format(lblDOJ.Caption, "DD-MMM-YYYY")
            !DOl = Format(lblDOL.Caption, "DD-MMM-YYYY")
            !Curr = "Month : " + lblMonth.Caption + " Year : " + lblYear.Caption + " Day : " + LblDay.Caption
            !BalPL = Val(lblplDays.Caption)
            !PLYear = lblplYear.Caption
            !PLAMT = Val(lblPLAmt.Caption)
            !CPL = Val(TxtCPL.text)
            !BPL = Val(txtPLBal.text)
            !GRYear = lblGYear.text
            !GRDays = Val(lblGDays.text)
            !GRAmt = Val(lblGrTot.Caption)
            !FWA = Val(txtFWEAmt.text)
            !FWD = IIf(OptYes.Value = True, Val(txtFWDAmt.text), 0)
            !Bonus = Val(txtBonus.text)
            !TotalAllow = Val(lblAllowTot.Caption)
            !TotalDed = Val(lblDTot.Caption)
            !LoanAmt = Val(txtLoanAmt.text)
            !ESIC = Val(lblESIC.Caption)
            !PF = Val(lblPF.Caption)
            !PROFTAX = Val(LblPtax.Caption)
            !FullAmt = Val(lblGTot.Caption)
            !NetSalary = Val(LblTot.Caption)
            !Other = Val(txtOtherAmt.text)
            If Val(LblDay.Caption) = 0 Then
                !Days = Val(txtDays.text)
            Else
                !Days = LblDay.Caption
            End If
            .Update
            .Close
        End With
    
    MsgBox "Record saved", vbOKOnly + vbInformation
End Sub

Private Sub Form_Load()
    Me.Top = 0
    Me.Width = 13110
    Me.Height = 11520 'Me.Height = Screen.Height - 500
    Dim mRs As New ADODB.Recordset
    mRs.Open "Select Code,Name From " + mnTfatSet + ".dbo.TfatComp", cnndatabase, adOpenDynamic, adLockReadOnly
    CmbComp.Clear
    Do While mRs.EOF <> True
        CmbComp.AddItem mRs!Code + "-" + mRs!Name
        mRs.MoveNext
    Loop
    mRs.Close
    CmbComp.text = CmbComp.List(0)
    If FindValue("Select Isnull(Name,'') From Sysobjects where name ='EmpFullnFinal'") = "" Then
        Dim mStr As String
        mStr = "Create TAble EMPFullnFinal (Days Money,Branch varchar(6),Empid varchar(10),EDate Datetime,Location varchar(254)," _
            & "    Department varchar(254),Division varchar(254),Post varchar(254),BasicSalary Money,AllAmt1 money,AllAmt2 Money,AllAmt3 Money,AllAmt4 Money,AllAmt5 Money,AllAmt6 Money," _
            & "     AllAmt7 Money,GrossSalary Money,NetSalary Money,DOJ Datetime,DOL Datetime,Curr Varchar(100),BalPL Money,PLAmt Money,PLYear varchar(10),GrYear Money,GRDays Money," _
            & "     GRAmt Money,FWA Money,Bonus Money,FWD Money,TotalAllow Money,TOtalDed Money,LoanAmt Money,ESIC Money,PF Money,ProfTax Money,FullAmt Money)"
        cnndatabase.Execute mStr
        
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpFullNFinal' And Column_Name='Days'") = "" Then
              cnndatabase.Execute "Alter Table EmpFullnFinal Add Days Money "
              cnndatabase.Execute "Update EmpFullnFinal set Days =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpFullNFinal' And Column_Name='CPL'") = "" Then
              cnndatabase.Execute "Alter Table EmpFullnFinal Add CPL Money "
              cnndatabase.Execute "Update EmpFullnFinal set CPL =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpFullNFinal' And Column_Name='BPL'") = "" Then
              cnndatabase.Execute "Alter Table EmpFullnFinal Add BPL Money "
              cnndatabase.Execute "Update EmpFullnFinal set BPL =0 "
    End If
      If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpFullNFinal' And Column_Name='Other'") = "" Then
              cnndatabase.Execute "Alter Table EmpFullnFinal Add Other Money "
              cnndatabase.Execute "Update EmpFullnFinal set other =0 "
    End If
End Sub
Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function

Private Sub Gettot()
    lblAllowTot.Caption = Val(LblTot.Caption) + Val(lblPLAmt.Caption) + Val(lblGrTot.Caption) + Val(txtFWEAmt.text) + Val(txtBonus.text)
    lblDTot.Caption = Val(lblESIC.Caption) + Val(lblPF.Caption) + Val(LblPtax.Caption) + IIf(OptYes.Value = True, Val(txtFWDAmt.text), 0) + Val(txtLoanAmt.text) + Val(txtOtherAmt.text)
    lblGTot.Caption = Val(lblAllowTot.Caption) - Val(lblDTot.Caption)
End Sub

Private Sub lblGYear_Change()
        If Val(lblGYear.text) >= 5 Then lblGrTot.Caption = Round(Val(Val(lblBasic.Caption) * 15 * Val(lblGYear.text)) / 26, 0)
        Gettot
End Sub

Private Sub OptNo_Click()
    If OptNo.Value = True Then
        txtFWDAmt.Visible = False
        txtFWDAmt.text = 0
    Else
        txtFWDAmt.Visible = True
        Dim mYear As String
        mYear = ReadFile("TFATFWD.inf", App.Path)
        txtFWDAmt.text = Val(lblGSalary.Caption) * Val(mYear)
        'txtFWDAmt.text = Val(lblGSalary.Caption) * 3
    End If
End Sub

Private Sub OptYes_Click()
    If OptYes.Value = True Then
        txtFWDAmt.Visible = True
        Dim mYear As String
        mYear = ReadFile("\TfatFWD.inf", App.Path)
        txtFWDAmt.text = Val(lblGSalary.Caption) * Val(mYear)
    Else
        txtFWDAmt.Visible = False
        txtFWDAmt.text = 0
    End If
End Sub

Private Sub printdoc1_cancelprint()
    printdoc1.Visible = False
End Sub

Private Sub printdoc1_printdoc()
    ' pointerglass
    Call PrintVoucher(lblEmpid.Caption, printdoc1.mdesignname)
    printdoc1.Visible = False
    'txtcopy.Visible = True
    'pointerdefault
End Sub

Private Sub txtBonus_Change()
    Gettot
End Sub

Private Sub TxtCPL_Change()
    lblplDays.Caption = Val(txtPLBal.text) + Val(TxtCPL.text)
    CAlcPL
    Gettot
End Sub

Private Sub txtDays_LostFocus()
    If Val(txtDays.text) > 31 Then
        MsgBox "Days not allow more than month's day", vbOKOnly + vbInformation
        txtDays.SetFocus
    End If
End Sub

Private Sub txtFWDAmt_Change()
    Gettot
End Sub

Private Sub txtFWEAmt_Change()
     Gettot
End Sub

Private Sub txtLoanAmt_Change()
    Gettot
End Sub
Public Function OpenRsAdd(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, ByVal xSqlstr As String)
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xdatabase + " where 1=2"), cnndatabase, adOpenDynamic, adLockOptimistic, adCmdText
End Function
Public Function NullValueChange(xdatabase As ADODB.Recordset)
    Dim i As Integer, mTouchValue As Double
    mTouchValue = Format(Now, "YYYYMMDDHHMM")
    For i = 1 To xdatabase.Fields.Count - 1
        If xdatabase.Fields(i).Type = 200 Then 'varchar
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
        ElseIf xdatabase.Fields(i).Type = 17 Then 'tinyint
            xdatabase.Fields(i) = 0
        End If
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = mTouchValue
    Next
End Function

Private Sub txtOtherAmt_Change()
        Gettot
    
End Sub

Private Sub txtPLBal_Change()
    lblplDays.Caption = Val(txtPLBal.text) + Val(TxtCPL.text)
      CAlcPL
      Gettot
End Sub

Private Sub CAlcPL()
        Dim mTdays  As Double
        Dim mD As Date
        If lblDOL.Caption = "LEAVE DATE" Then Exit Sub
        mD = lblDOL.Caption
        'mTdays = Day(DateAdd("m", 1, mD - Day(mD) + 1) - 1)
        mTdays = 30
        lblPLAmt.Caption = Val(Val(lblGSalary.Caption) / Val(mTdays)) * Val(lblplDays.Caption)
End Sub
Private Function PrintVoucher(xsrl As String, xdesignname As String)
On Error Resume Next
    Dim msqlstr As String, mpage As String, i As Integer
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    FirstPage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    mpage = 1
    For i = 0 To mpage - 1
    Dim rsDocDesign As New ADODB.Recordset
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + mnTfatSet + ".dbo.tfatformats where code='" + xdesignname + "'", cnndatabase, adOpenStatic, adLockReadOnly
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
        rsDocDesign.Open "select * from " + mnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", cnndatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            msqlstr = " From EMPFullnFinal Where Empid  In  ('" + xsrl + "')"
            Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        
        'Col.Header Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + mnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", cnndatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            msqlstr = " From EMPFullnFinal Where Empid  In  ('" + xsrl + "')"
            Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        
        lastpage = True
        'Footer Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + mnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", cnndatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            msqlstr = " From EMPFullnFinal Where Empid  In  ('" + xsrl + "')"
            Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        Printer.EndDoc
        FirstPage = False
        multiplepage = False
        lastpage = False
        pageno = 0
    Next
End Function

Public Function PrintDocHeader(rsdoc As ADODB.Recordset, mpsqlstr As String, mTopMargin As Integer, mLeftMargin As Integer)
On Error Resume Next
    'Justfy  1=Right 0=Left
    Dim rsprint As New ADODB.Recordset
    Dim mprintsql As String
    Dim msqlstr As String
    Dim mNo As Integer
    Call docprintfield(rsdoc)
    'transferintextfile "select " + msqlstrprint + " " + mpsqlstr
    
    If msqlstrprint <> "" Then
        rsprint.CursorLocation = adUseClient
        rsprint.Open "select " + msqlstrprint + " " + mpsqlstr, cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    End If
    rsdoc.MoveFirst
    If rsdoc.EOF = False Then
        rsdoc.MoveFirst
        Do Until rsdoc.EOF
            If rsdoc.Fields("ControlType") = "T" And rsdoc.Fields("OnPage") <> 3 Then
                mNo = mNo + 1
                Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc.Fields("Caption"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
            End If
            If rsdoc.Fields("ControlType") = "E" And rsdoc.Fields("OnPage") <> 3 Then
                If InStr(1, rsdoc.Fields("Equation"), "~") <> 0 Then
                    If rsprint.EOF = False Then
                        mNo = mNo + 1
                        'Changed By Jignesh 25-03-2010 set first page, last page
                        'Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                        If rsdoc!OnPage = 2 And lastpage = True Then
                            Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                        ElseIf rsdoc!OnPage = 1 And FirstPage = True Then
                            Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                        Else
                            Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                        End If
                    End If
                Else
                    mNo = mNo + 1
                
                    'Changed By Jignesh 25-03-2010 set first page, last page
                    'Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mno))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                    If rsdoc!OnPage = 2 And lastpage = True Then
                        Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                    ElseIf rsdoc!OnPage = 1 And FirstPage = True Then
                        Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                    ElseIf rsdoc!OnPage = 0 Then
                        On Error Resume Next
                        Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                    End If
                End If
            End If
            If rsdoc.Fields("ControlType") = "B" And rsdoc.Fields("OnPage") <> 3 Then
                Call printbox(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"))
            End If
            If rsdoc.Fields("ControlType") = "L" And rsdoc.Fields("OnPage") <> 3 Then
                If rsdoc.Fields("x1") = rsdoc.Fields("x2") Then
                    'Vertical Line
                    Call printline(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, 15, rsdoc.Fields("y2"), rsdoc.Fields("ControlType"))
               ElseIf rsdoc.Fields("y1") = rsdoc.Fields("y2") Then
                    'Horizontal Line
                    Call printline(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, 15, rsdoc.Fields("x2"), rsdoc.Fields("ControlType"))
               End If
            End If
            If rsdoc.Fields("ControlType") = "P" Then
                If rsdoc.Fields("Caption") <> "" Then Call printpicture(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("Caption"), App.Path, rsdoc.Fields("cond"))
            End If
            rsdoc.MoveNext
        Loop
    End If
    If msqlstrprint <> "" Then rsprint.Close
End Function


Public Function printdocfooter(rsdoc As ADODB.Recordset, mpsqlstr As String, mTopMargin As Integer, mLeftMargin As Integer)
    Dim rsprint As New ADODB.Recordset
    Dim mprintsql As String
    Dim msqlstr As String
    Dim mcurrentx As Integer
    Dim mcurrenty As Integer
    Dim mNo As Integer
    Call docprintfield(rsdoc)
    If msqlstrprint <> "" Then
        rsprint.CursorLocation = adUseClient
        rsprint.Open "select " + msqlstrprint + " " + mpsqlstr, cnndatabase, adOpenStatic, adLockReadOnly
    End If
    rsdoc.MoveFirst
    If rsdoc.EOF = False Then
        rsdoc.MoveFirst
        Do Until rsdoc.EOF
            If rsdoc("ControlType") = "T" And rsdoc("OnPage") <> 3 Then
                Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc.Fields("caption"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
            End If
            If rsdoc.Fields("ControlType") = "TXT" And rsdoc.Fields("OnPage") <> 3 Then
                If Mid(rsdoc.Fields("Equation"), 1, 1) <> "~" Then
                    mNo = mNo + 1
                    If rsprint.EOF = False Then
                        If rsdoc.Fields("fldprint") = "A" Then
                            Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                        ElseIf rsdoc.Fields("fldprint") = "L" And lastpage = True Then
                            Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                        ElseIf rsdoc.Fields("fldprint") = "F" And FirstPage = True Then
                            Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                        End If
                    End If
                Else
                    If rsdoc!OnPage = 2 And lastpage = True Then
                        Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                    ElseIf rsdoc!OnPage = 1 And FirstPage = True Then
                        Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                    Else
                        Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                    End If
                End If
            End If
            If rsdoc("ControlType") = "B" And rsdoc("OnPage") <> 3 Then
                Printer.DrawMode = 10
                Call printbox(rsdoc("Y1") + mTopMargin, rsdoc("X1") + mLeftMargin, rsdoc("Height"), rsdoc("Width"))
            End If
            If rsdoc("ControlType") = "LNV" And rsdoc("OnPage") <> 3 Then
                Call printline(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("ControlType"))
            End If
            If rsdoc("ControlType") = "LNH" And rsdoc("OnPage") <> 3 Then
                Call printline(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("ControlType"))
            End If
            If rsdoc.Fields("ControlType") = "PIC" Then
                If rsdoc.Fields("fldcaption") <> "" Then
                    msqlstr = "select " + rsdoc("fldcaption") + " as printstr " + mpsqlstr
                    Dim rsprintx As New ADODB.Recordset
                    rsprintx.CursorLocation = adUseClient
                    rsprintx.Open msqlstr, cnndatabase, adOpenKeyset, adLockPessimistic
                    If rsprintx.EOF = False Then
                        Call printpicture(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsprintx.Fields("printstr"), rsdoc.Fields("fldcaption"), rsdoc.Fields("cond"))
                    End If
                    rsprintx.Close
                Else
                    Call printpicture(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("Equation"), rsdoc.Fields("fldcaption"), rsdoc.Fields("cond"))
                End If
            End If
            rsdoc.MoveNext
        Loop
    End If
    If msqlstrprint <> "" Then rsprint.Close
End Function

Public Function printfunction(ByVal mdatafield As String, mtext As String, mx As Integer, my As Integer, mHeight As Integer, mWidth As Integer, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As Integer, mnumeric As String, mdec As Integer, msqlstr As String, mcondition As String)
    Dim mfunc As String
    Dim mtable As String
    Dim mgetfld As String
    Dim msourcefld As String
    Dim mtargetfld As String
    Dim mcolval As String
    Dim mpos As Integer
    Dim moperator As String
    Dim mcolno As Integer
    Dim msql As String
    Dim mdatafld As String
    Dim rsFind As New ADODB.Recordset
    Dim mstartrange As Integer
    Dim mhash As String
    Dim mendrange As Integer
    If InStr(1, mdatafield, "{") <> 0 Then
       mfunc = Mid(mdatafield, 2, InStr(2, mdatafield, "{") - 2)
    Else
       Exit Function
    End If
    Dim rsfunc As New ADODB.Recordset
    Select Case UCase(Mid(mfunc, 2))
        Case "PAGENO"
            Printer.CurrentY = my
            Printer.Font = mfont
            Printer.FontSize = mfontsize
            Printer.FontBold = mbold
            Printer.FontItalic = mitalic
            Printer.FontUnderline = munderline
            mtext = Str(pageno)
            If mnumeric = "Y" Then
                mhash = Replace(Space(12), " ", "#")
                mhash = mhash + "0"
                If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                mtext = Format(Val(mtext), mhash)
            End If
            If malign = 0 Then
                Printer.CurrentX = mx
            ElseIf malign = 2 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
            End If
            Printer.Print mtext
        Case "COLVAL"
            '~ColVal{10}
            mcolno = Val(Mid(mdatafield, InStr(2, mdatafield, "{") + 1, InStr(2, mdatafield, "}") - 1))
            'printfunction = GridData.TextMatrix(mRow, mcolno)
        Case "FLDSEEK"
            '~FldSeek{ColorSeries,Code,Name,=,~Col{10}}
            'select name from colorseries where code='125252'
            mdatafld = Mid(mdatafield, 10, Len(mdatafield))
            mtable = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
            mdatafld = Mid(mdatafld, Len(mtable) + 2, Len(mdatafld))
            mgetfld = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
            mdatafld = Mid(mdatafld, Len(mgetfld) + 2, Len(mdatafld))
            mtargetfld = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
            mdatafld = Mid(mdatafld, Len(mtargetfld) + 2, Len(mdatafld))
            moperator = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
            mdatafld = Mid(mdatafld, Len(moperator) + 2, Len(mdatafld))
            mdatafld = Mid(mdatafld, 1, Len(mdatafld) - 2)
            mcolno = Val(Mid(mdatafld, 9, 3))
            'mcolval = GridData.TextMatrix(mRow, mcolno)
            msql = "select " + mgetfld + " as getfield from " + mtable + " where " + mtargetfld + moperator + "'" + mcolval + "'"
            'rsfunc.Open msql, cnnfunc, adOpenKeyset, adLockPessimistic
            If rsfunc.EOF = False Then
               printfunction = rsfunc("getfield")
            End If
            rsfunc.Close
        Case "SERIALNO"
            serialno = serialno + 1
            Printer.CurrentY = my
            Printer.Font = mfont
            Printer.FontSize = mfontsize
            Printer.FontBold = mbold
            Printer.FontItalic = mitalic
            Printer.FontUnderline = munderline
            mtext = Str(serialno)
            If mnumeric = "Y" Then
                mhash = Replace(Space(12), " ", "#")
                mhash = mhash + "0"
                If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                mtext = Format(Val(mtext), mhash)
            End If
            If malign = 0 Then
                Printer.CurrentX = mx
            ElseIf malign = 2 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
            End If
            Printer.Print mtext
        Case "SERIALNUMBER"
            serialno = serialno + 1
            Printer.CurrentY = my
            Printer.Font = mfont
            Printer.FontSize = mfontsize
            Printer.FontBold = mbold
            Printer.FontItalic = mitalic
            Printer.FontUnderline = munderline
            mtext = Str(serialno)
            If mnumeric = "Y" Then
                mhash = Replace(Space(12), " ", "#")
                mhash = mhash + "0"
                If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                mtext = Format(Val(mtext), mhash)
            End If
            If malign = 0 Then
                Printer.CurrentX = mx
            ElseIf malign = 2 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
            End If
            Printer.Print mtext
        Case "AMOUNTINWORDS"
            Dim rsamt As New ADODB.Recordset
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, "{") + 1, Len(mdatafield))
            mtargetfld = Mid(mdatafield, 1, InStr(2, mdatafield, "}") - 1)
            rsamt.CursorLocation = adUseClient
            rsamt.Open "select " + mtargetfld + " as printstr " + msqlstr, cnndatabase, adOpenStatic, adLockReadOnly
            If rsamt.EOF = False Then
                mtext = amountinwords("", rsamt.Fields("printstr"))
            Else
                mtext = "Zero Only"
            End If
            Printer.CurrentY = my
            Printer.Font = mfont
            Printer.FontSize = mfontsize
            Printer.FontBold = mbold
            Printer.FontItalic = mitalic
            Printer.FontUnderline = munderline
            If malign = 0 Then
                Printer.CurrentX = mx
            ElseIf malign = 2 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
            End If
            Printer.Print mtext
        Case "COLUMNTOTAL"
            '~COLUMNTOTAL{1}
            mcolno = Val(Mid(mdatafield, InStr(2, mdatafield, "{") + 1, InStr(2, mdatafield, "}") - 1))
            Printer.CurrentY = my
            Printer.Font = mfont
            Printer.FontSize = mfontsize
            Printer.FontBold = mbold
            Printer.FontItalic = mitalic
            Printer.FontUnderline = munderline
            mtext = Str((mcolno))
            If mnumeric = "Y" Then
                mhash = Replace(Space(12), " ", "#")
                mhash = mhash + "0"
                If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                mtext = Format(Val(mtext), mhash)
            End If
            If malign = 0 Then
                Printer.CurrentX = mx
            ElseIf malign = 2 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
            End If
            Printer.Print mtext
        Case "RECSET"
            'select name from colorseries where code='125252'                   mdatafld = Mid(mdatafield, 10, Len(mdatafield))
            '~RECSET{select name as printstr from colorseries where code=pickfield,workorder.name)
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, "{") + 1, Len(mdatafield))
            msql = Mid(mdatafield, 1, InStr(1, mdatafield, "!") - 1)
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, "!") + 1, Len(mdatafield))
            msourcefld = Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1)
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mHeight = Val(Mid(mdatafield, 1, InStr(1, mdatafield, "}") - 1))
            rsFind.CursorLocation = adUseClient
            rsFind.Open "select " + msourcefld + " as sourcefield " + msqlstr, cnndatabase, adOpenStatic, adLockReadOnly
            If rsFind.EOF = False Then
                If IsNull(rsFind.Fields("sourcefield")) = True Then
                    Exit Function
                End If
                msourcefld = rsFind.Fields("sourcefield")
                rsFind.Close
                msql = Replace(UCase(msql), "PICKFIELD", "'" + msourcefld + "'")
                rsFind.CursorLocation = adUseClient
                rsFind.Open msql, cnndatabase, adOpenStatic, adLockReadOnly
                If rsFind.EOF = False Then
                    rsFind.MoveFirst
                    Do Until rsFind.EOF
                        mtext = rsFind.Fields("printstr")
                        Printer.CurrentY = my
                        Printer.Font = mfont
                        Printer.FontSize = mfontsize
                        Printer.FontBold = mbold
                        Printer.FontItalic = mitalic
                        Printer.FontUnderline = munderline
                        If mnumeric = "Y" Then
                            mhash = Replace(Space(12), " ", "#")
                            mhash = mhash + "0"
                            If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                            mtext = Format(Val(mtext), mhash)
                        End If
                        If malign = 0 Then
                            Printer.CurrentX = mx
                        ElseIf malign = 2 Then
                            Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
                        ElseIf malign = 1 Then
                            Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
                        End If
                        Printer.Print mtext
                        my = my + mHeight
                        rsFind.MoveNext
                    Loop
                End If
                rsFind.Close
            Else
                rsFind.Close
            End If
        Case "SRNO"
            '~SRNO{1,50,2,250}
            Dim mstartno As Integer
            Dim mendno As Integer
            Dim mSno As Integer
            mstartno = Val(Mid(mdatafield, InStr(1, mdatafield, "{") + 1, InStr(1, mdatafield, ",") - InStr(1, mdatafield, "{") - 1))
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mendno = Val(Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1))
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mSno = Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1)
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mHeight = Mid(mdatafield, 1, InStr(1, mdatafield, "}") - 1)
            Do While mstartno <> mendno + 1
                Printer.CurrentY = my
                Printer.Font = mfont
                Printer.FontSize = mfontsize
                Printer.FontBold = mbold
                Printer.FontItalic = mitalic
                Printer.FontUnderline = munderline
                mtext = Trim(Str(mstartno))
                If malign = 0 Then
                    Printer.CurrentX = mx
                ElseIf malign = 2 Then
                    Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
                ElseIf malign = 1 Then
                    Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
                End If
                Printer.Print mtext
                my = my + mHeight
                mstartno = mstartno + mSno
                If mstartno > mendno + 1 Then mstartno = mendno + 1
            Loop
        Case "RECSETRANGE"
            '~RECSETRANGE{SELECT baleno + '   ' + pcsno AS printstr FROM PcsDetail WHERE ((trtype + trprefix + docno) IN (SELECT (trtype+trprefix+docno) FROM Inventory WHERE (wonumber = PICKFIELD) AND (trcode = 'GI') AND (flag = 'C'))) ORDER BY docdate, trtype + docno
            '!workorder.trbook+workorder.trcode+workorder.trtype+workorder.trprefix+workorder.docno+workorder.sno,300,6,10}
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, "{") + 1, Len(mdatafield))
            msql = Mid(mdatafield, 1, InStr(1, mdatafield, "!") - 1)
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, "!") + 1, Len(mdatafield))
            msourcefld = Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1)
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mHeight = Val(Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1))
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mstartrange = Val(Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1))
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mendrange = Val(Mid(mdatafield, 1, InStr(1, mdatafield, "}") - 1))
            rsFind.CursorLocation = adUseClient
            rsFind.Open "select " + msourcefld + " as sourcefield " + msqlstr, cnndatabase, adOpenStatic, adLockReadOnly
            If rsFind.EOF = False Then
                If IsNull(rsFind.Fields("sourcefield")) = True Then Exit Function
                msourcefld = rsFind.Fields("sourcefield")
                rsFind.Close
                msql = Replace(UCase(msql), "PICKFIELD", "'" + msourcefld + "'")
                rsFind.CursorLocation = adUseClient
                rsFind.Open msql, cnndatabase, adOpenStatic, adLockReadOnly
                If rsFind.EOF = False Then
                    mpos = 0
                    rsFind.MoveFirst
                    Do Until rsFind.EOF
                        mtext = rsFind.Fields("printstr")
                        mpos = mpos + 1
                        If mpos >= mstartrange And mpos <= mendrange Then
                            Printer.CurrentY = my
                            Printer.Font = mfont
                            Printer.FontSize = mfontsize
                            Printer.FontBold = mbold
                            Printer.FontItalic = mitalic
                            Printer.FontUnderline = munderline
                            If mnumeric = "Y" Then
                                mhash = Replace(Space(12), " ", "#")
                                mhash = mhash + "0"
                                If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                                mtext = Format(Val(mtext), mhash)
                            End If
                            If malign = 0 Then
                                Printer.CurrentX = mx
                            ElseIf malign = 2 Then
                                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
                            ElseIf malign = 1 Then
                                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
                            End If
                            Printer.Print mtext
                            my = my + mHeight
                        End If
                        rsFind.MoveNext
                    Loop
                End If
                rsFind.Close
            Else
                rsFind.Close
            End If
    End Select
End Function

Public Function docprintfield(ByVal rsdocprint As ADODB.Recordset)
    Dim mNo As Integer
    msqlstrprint = ""
    If rsdocprint.RecordCount > 0 Then
        rsdocprint.MoveFirst
        Do Until rsdocprint.EOF
            'If rsdocprint.Fields("ControlType") = "E" And Mid(rsdocprint.Fields("Equation"), 1, 1) <> "~" Then
            If rsdocprint.Fields("ControlType") = "E" And InStr(1, rsdocprint.Fields("Equation"), "~") = 0 Then
                mNo = mNo + 1
                If Trim(rsdocprint.Fields("cond")) = "" Then
                    msqlstrprint = msqlstrprint + rsdocprint.Fields("Equation") + " as ts" + Trim(Str(mNo)) + ","
                Else
                    If rsdocprint.Fields("FldType") = "S" Then
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then " + rsdocprint.Fields("Equation") + " else 0 end )" + " as ts" + Trim(Str(mNo)) + ","
                    Else
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then " + rsdocprint.Fields("Equation") + " else '' end )" + " as ts" + Trim(Str(mNo)) + ","
                    End If
                End If
            'New Part add
            ElseIf rsdocprint.Fields("ControlType") = "T" And InStr(1, rsdocprint.Fields("Equation"), "~") = 0 Then
                mNo = mNo + 1
                If Trim(rsdocprint.Fields("cond")) = "" Then
                    msqlstrprint = msqlstrprint + "'" + rsdocprint.Fields("Caption") + "' as ts" + Trim(Str(mNo)) + ","
                Else
                    If rsdocprint.Fields("FldType") = "S" Then
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then '" + rsdocprint.Fields("Caption") + "' else '' end )" + " as ts" + Trim(Str(mNo)) + ","
                    Else
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then '" + rsdocprint.Fields("Caption") + "' else '' end )" + " as ts" + Trim(Str(mNo)) + ","
                    End If
                End If
            ElseIf InStr(1, rsdocprint.Fields("Equation"), "~") <> 0 Then
                mNo = mNo + 1
                'If InStr(1, rsdocprint.Fields("Equation"), "~") <> 0 Then msqlstrprint = msqlstrprint + "'' as ts" + Trim(Str(mno)) + ","
                msqlstrprint = msqlstrprint + "'~F' as ts" + Trim(Str(mNo)) + ","
            End If
            rsdocprint.MoveNext
        Loop
    End If
    If msqlstrprint <> "" Then msqlstrprint = Mid(msqlstrprint, 1, Len(msqlstrprint) - 1)
    'transferintextfile msqlstrprint
End Function

Public Function printtxt(mx As Integer, my As Integer, mHeight As Integer, mWidth As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As Integer, mnumeric As String, mdec As Integer)
    Dim mhash As String
    Printer.CurrentY = my
    Printer.Font = mfont
    Printer.FontSize = mfontsize
    Printer.FontBold = mbold
    Printer.FontItalic = mitalic
    Printer.FontUnderline = munderline
    If mnumeric = "Y" Then
        mhash = Replace(Space(12), " ", "#")
        mhash = mhash + "0"
        If mdec <> 0 Then mhash = mhash + Replace(Space(mdec), " ", "0")
        mtext = Format(mtext, mhash)
    End If
    If malign = 0 Then
        Printer.CurrentX = mx
    ElseIf malign = 2 Then
        Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
    ElseIf malign = 1 Then
        Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
    End If
    Printer.Print mtext
End Function

Public Function printstr(mx As Integer, my As Integer, mHeight As Integer, mWidth As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As Boolean, mitalic As Boolean, munderline As Boolean, malign As Integer, mnumeric As String, mdec As Integer, mwordwrap As Boolean)
    If mtext = "" Then Exit Function
    Dim mhash As String
    Dim mtextheight As Integer
    mtopbodynew = 0
    Printer.CurrentY = my
    Printer.Font = mfont
    Printer.FontSize = mfontsize
    Printer.FontBold = IIf(mbold = True, True, False)
    Printer.FontItalic = IIf(mitalic = True, True, False)
    Printer.FontUnderline = IIf(munderline = True, True, False)
    If mnumeric = "S" Then
        mhash = Replace(Space(12), " ", "#")
        mhash = mhash + "0"
        If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
        mtext = Format(Val(mtext), mhash)
    End If
    If malign = 0 Then
        Printer.CurrentX = mx
    ElseIf malign = 2 Then
        Printer.CurrentX = mx + ((mWidth - Printer.TextWidth(mtext)) / 2)
    ElseIf malign = 1 Then
        Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext)) - 50
    End If
    mx = Printer.CurrentX
    If mwordwrap = False Then
        Printer.Print mtext
        mtopbodynew = mHeight
    Else
        If Printer.TextWidth(mtext) > mWidth Then
            Dim mStr As String
            Dim mStr1 As String
            Dim mline As String
            Dim mpos As Integer
            Dim mx1 As Integer
            mStr = mtext
            mLen = Len(mtext)
            mWidth = mWidth
            mline = ""
            Do While mLen <> 0
                mpos = InStr(1, mStr, " ")
                mx1 = InStr(1, mStr, Chr(13))
                If mpos <> 0 Then
                    mStr1 = Mid(mStr, 1, mpos)
                Else
                    mpos = Len(mStr)
                    mStr1 = Mid(mStr, 1, mpos)
                End If
                If mx1 = 0 And mpos = 0 Then mLen = 0
                If (Printer.TextWidth(mline) + Printer.TextWidth(mStr1)) > mWidth Then
                    Printer.CurrentX = mx
                    Printer.Print mline
                    If gSubtype = "GT" Or gSubtype = "IP" Then
                        mbodynarrheight = mbodynarrheight
                        mtopbodynew = mtopbodynew
                    Else
                        mbodynarrheight = mbodynarrheight + 250
                        mtopbodynew = mtopbodynew + 250
                    End If
                    
                    mline = ""
                End If
                mline = mline + mStr1
                If (mLen - Len(mStr1)) <> 0 Then
                    mStr = Mid(mStr, mpos + 1, Len(mStr))
                End If
                If mLen = 0 Then
                    Printer.CurrentX = mx
                    Printer.Print mline
                    mbodynarrheight = mbodynarrheight + 250
                    mtopbodynew = mtopbodynew + 250
                End If
            Loop
        Else
            Printer.Print mtext
            mtopbodynew = mHeight
        End If
    End If
End Function

Private Function printtxw(mx As Integer, my As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String)
    Dim mh As Integer
    Dim mw As Integer
    Dim mxz As Integer
    Dim mxyz As String
    Dim mcnt As Integer
    Dim mpos As Integer
    mxyz = mtext
    mcnt = 0
    Do While mxz <> 25
        mpos = InStr(1, mxyz, Chr(13))
        If mpos <> 0 Then
            mcnt = mcnt + 1
            Printer.CurrentX = mx
            Printer.CurrentY = my
            Printer.Font = mfont
            Printer.FontSize = mfontsize
            Printer.FontBold = mbold
            Printer.FontItalic = mitalic
            Printer.FontUnderline = munderline
            Printer.Print Trim(Mid(mxyz, 1, mpos - 1))
            mxyz = Mid(mxyz, mpos + 2, Len(mxyz))
            my = my + 250
        Else
            mxz = 25
        End If
    Loop
End Function

Public Function printnum(mx As Integer, my As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As String, mLength As Integer, mdec As Integer)
    Dim mhash As String
    mhash = Replace(Space(mLength), " ", "#")
    mhash = mhash + "0."
    mhash = mhash + Replace(Space(mdec), " ", "0")
    Printer.CurrentX = mx
    If malign = "R" Then
        Printer.CurrentX = mx
    '          Printer.CurrentX = (Printer.ScaleWidth - Printer.TextWidth(Format(mtext, mhash)))
        Printer.CurrentX = mx - Printer.TextWidth(Format(mtext, mhash))
    End If
    If malign = "L" Then
        'Printer.CurrentX = mx + Printer.TextWidth(Format(mtext, mhash)) - Printer.TextWidth(Format(mtext, mhash))
    End If
    Printer.CurrentY = my
    Printer.Font = mfont
    Printer.FontSize = mfontsize
    Printer.FontBold = mbold
    Printer.FontItalic = mitalic
    Printer.FontUnderline = munderline
    Printer.Print Format(mtext, mhash)
End Function

Public Function printbox(mtop As Integer, mleft As Integer, mHeight As Integer, mWidth As Integer)
    'Printer.Line (mleft, mtop)-(mwidth, mheight), , B
    Printer.Line (mleft, mtop)-(mleft + mWidth, mtop + mHeight), , B
    'Printer.Line (Text1.Left, Text1.Top)-(Text1.Left + Text1.Width, Text1.Top + Text1.Height), , B
End Function

Public Function printline(mtop As Integer, mleft As Integer, mHeight As Integer, mWidth As Integer, mfldtype As String)
    Printer.Line (mleft, mtop)-(mleft + mWidth, mtop + mHeight), , B
    'Printer.Line (mleft, mtop)-(mleft + mwidth, mtop + mheight)
End Function

Public Function printpicture(mtop As Integer, mleft As Integer, mHeight As Integer, mWidth As Integer, mfldtext As String, mdatapath As String, mfldcond As String)
    'On Error Resume Next
    FrmDesktop.ImagePicture.Picture = LoadPicture(mdatapath + "\" + mfldtext)
    Printer.PaintPicture FrmDesktop.ImagePicture.Picture, mleft, mtop, mWidth, mHeight
    FrmDesktop.Hide
End Function

Public Function amountinwords(ByVal mxyz As String, ByVal mAmt As Currency)
    mword = ""
    
    If mAmt > 999999.99 And mAmt < 10000000 Then
        '10,50,250
        mamt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mHead + " Lac"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 3, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 5, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 6, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    
    
    ' Amount Calculate For Lacs.
    If mAmt > 99999.99 And mAmt < 1000000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mHead + " Lac"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 2, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 4, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 5, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 99,999 Thousand.
    If mAmt > 9999.99 And mAmt < 100000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 3, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 4, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 9,999 Thousand.
    If mAmt > 999.99 And mAmt < 10000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 2, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 3, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 999 Hundred
    If mAmt > 99.99 And mAmt < 1000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 2, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 99
    If mAmt > 9.99 And mAmt < 100 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    amountinwords = mword + " Only."
End Function

Public Function mword1(mx As Integer)
    If mx = 1 Then mHead = "One"
    If mx = 2 Then mHead = "Two"
    If mx = 3 Then mHead = "Three"
    If mx = 4 Then mHead = "Four"
    If mx = 5 Then mHead = "Five"
    If mx = 6 Then mHead = "Six"
    If mx = 7 Then mHead = "Seven"
    If mx = 8 Then mHead = "Eight"
    If mx = 9 Then mHead = "Nine"
    If mx = 10 Then mHead = "Ten"
    If mx = 11 Then mHead = "Eleven"
    If mx = 12 Then mHead = "Twelve"
    If mx = 13 Then mHead = "Thirteen"
    If mx = 14 Then mHead = "Fourteen"
    If mx = 15 Then mHead = "Fifteen"
    If mx = 16 Then mHead = "Sixteen"
    If mx = 17 Then mHead = "Seventeen"
    If mx = 18 Then mHead = "Eighteen"
    If mx = 19 Then mHead = "Ninteen"
    If mx = 20 Then mHead = "Twenty"
    If mx = 21 Then mHead = "Twentyone"
    If mx = 22 Then mHead = "Twentytwo"
    If mx = 23 Then mHead = "Twentythree"
    If mx = 24 Then mHead = "Twentyfour"
    If mx = 25 Then mHead = "Twentyfive"
    If mx = 26 Then mHead = "Twentysix"
    If mx = 27 Then mHead = "Twentyseven"
    If mx = 28 Then mHead = "Twentyeight"
    If mx = 29 Then mHead = "Twentynine"
    If mx = 30 Then mHead = "Thirty"
    If mx = 31 Then mHead = "Thirtyone"
    If mx = 32 Then mHead = "Thirtytwo"
    If mx = 33 Then mHead = "Thirtythree"
    If mx = 34 Then mHead = "Thirtyfour"
    If mx = 35 Then mHead = "Thirtyfive"
    If mx = 36 Then mHead = "Thirtysix"
    If mx = 37 Then mHead = "Thirtyseven"
    If mx = 38 Then mHead = "Thirtyeight"
    If mx = 39 Then mHead = "Thirtynine"
    If mx = 40 Then mHead = "Forty"
    If mx = 41 Then mHead = "Fortyone"
    If mx = 42 Then mHead = "Fortytwo"
    If mx = 43 Then mHead = "Fortythree"
    If mx = 44 Then mHead = "Fortyfour"
    If mx = 45 Then mHead = "Fortyfive"
    If mx = 46 Then mHead = "Fortysix"
    If mx = 47 Then mHead = "Fortyseven"
    If mx = 48 Then mHead = "Fortyeight"
    If mx = 49 Then mHead = "Fortynine"
    If mx = 50 Then mHead = "Fifty"
    If mx = 51 Then mHead = "Fiftyone"
    If mx = 52 Then mHead = "Fiftytwo"
    If mx = 53 Then mHead = "Fiftythree"
    If mx = 54 Then mHead = "Fiftyfour"
    If mx = 55 Then mHead = "Fiftyfive"
    If mx = 56 Then mHead = "Fiftysix"
    If mx = 57 Then mHead = "Fiftyseven"
    If mx = 58 Then mHead = "Fiftyeight"
    If mx = 59 Then mHead = "Fiftynine"
    If mx = 60 Then mHead = "Sixty"
    If mx = 61 Then mHead = "Sixtyone"
    If mx = 62 Then mHead = "Sixtytwo"
    If mx = 63 Then mHead = "Sixtythree"
    If mx = 64 Then mHead = "Sixtyfour"
    If mx = 65 Then mHead = "Sixtyfive"
    If mx = 66 Then mHead = "Sixtysix"
    If mx = 67 Then mHead = "Sixtyseven"
    If mx = 68 Then mHead = "Sixtyeight"
    If mx = 69 Then mHead = "Sixtynine"
    If mx = 70 Then mHead = "Seventy"
    If mx = 71 Then mHead = "Seventyone"
    If mx = 72 Then mHead = "Seventytwo"
    If mx = 73 Then mHead = "Seventythree"
    If mx = 74 Then mHead = "Seventyfour"
    If mx = 75 Then mHead = "Seventyfive"
    If mx = 76 Then mHead = "Seventysix"
    If mx = 77 Then mHead = "Seventyseven"
    If mx = 78 Then mHead = "Seventyeight"
    If mx = 79 Then mHead = "Seventynine"
    If mx = 80 Then mHead = "Eighty"
    If mx = 81 Then mHead = "Eightyone"
    If mx = 82 Then mHead = "Eightytwo"
    If mx = 83 Then mHead = "Eightythree"
    If mx = 84 Then mHead = "Eightyfour"
    If mx = 85 Then mHead = "Eightyfive"
    If mx = 86 Then mHead = "Eightysix"
    If mx = 87 Then mHead = "Eightyseven"
    If mx = 88 Then mHead = "Eightyeight"
    If mx = 89 Then mHead = "Eightynine"
    If mx = 90 Then mHead = "Ninety"
    If mx = 91 Then mHead = "Ninetyone"
    If mx = 92 Then mHead = "Ninetytwo"
    If mx = 93 Then mHead = "Ninetythree"
    If mx = 94 Then mHead = "Ninetyfour"
    If mx = 95 Then mHead = "Ninetyfive"
    If mx = 96 Then mHead = "Ninetysix"
    If mx = 97 Then mHead = "Ninetyseven"
    If mx = 98 Then mHead = "Ninetyeight"
    If mx = 99 Then mHead = "Ninetynine"
    If mx = 100 Then mHead = "Hundred"
End Function

Public Function CenterMe(mForm As Form)
    Dim mHeight As Integer, mWidth As Integer
    mHeight = MDIForm1.StatusBar1.Top
    mWidth = MDIForm1.Width
    mForm.Top = ((mHeight - mForm.Height) / 2)
    mForm.Left = ((mWidth - mForm.Width) / 2)
End Function


Public Function ReadFile(ByVal xFile As String, xPath As String) As String
    ReadFile = ""
    Dim MyChar
    MyChar = ""
    'On Error GoTo mfilenotfound
    Open xPath + xFile For Input As #1   ' Open file.
    Do While Not EOF(1)   ' Loop until end of file.
        MyChar = Input(1, #1)   ' Get one character.
        ReadFile = ReadFile + MyChar
        Debug.Print MyChar
    Loop
    Close #1
    
    ' Close file.
'mfilenotfound:
 '   ReadFile = ""
    
'    If Dir(xPath + xFile, vbHidden) = "" Then Exit Function
'    Open xPath + xFile For Input As #1
'    On Error Resume Next    ' to avoid input past eof error
'    Input #1, ReadFile
'    On Error GoTo 0
'    Close #1

End Function

