VERSION 5.00
Begin VB.UserControl excise 
   ClientHeight    =   6615
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9375
   ScaleHeight     =   6615
   ScaleWidth      =   9375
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
      Left            =   8160
      Style           =   1  'Graphical
      TabIndex        =   60
      Top             =   6000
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
      Left            =   7080
      Style           =   1  'Graphical
      TabIndex        =   59
      Top             =   6000
      Width           =   975
   End
   Begin VB.TextBox txtreason 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1800
      TabIndex        =   58
      Top             =   5400
      Width           =   4455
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
      ItemData        =   "excise.ctx":0000
      Left            =   1800
      List            =   "excise.ctx":0019
      Style           =   2  'Dropdown List
      TabIndex        =   57
      Top             =   4920
      Width           =   4455
   End
   Begin VB.CheckBox chkclaim 
      Caption         =   "Under Claim For Rebate"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   7800
      TabIndex        =   54
      Top             =   3480
      Width           =   1335
   End
   Begin VB.TextBox Text30 
      Alignment       =   1  'Right Justify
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
      Height          =   350
      Left            =   6000
      TabIndex        =   53
      Top             =   4320
      Width           =   1200
   End
   Begin VB.TextBox Text29 
      Alignment       =   1  'Right Justify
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
      Height          =   350
      Left            =   6000
      TabIndex        =   52
      Top             =   3960
      Width           =   1200
   End
   Begin VB.TextBox Text28 
      Alignment       =   1  'Right Justify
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
      Height          =   350
      Left            =   6000
      TabIndex        =   51
      Top             =   3600
      Width           =   1200
   End
   Begin VB.TextBox Text27 
      Alignment       =   1  'Right Justify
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
      Height          =   350
      Left            =   6000
      TabIndex        =   50
      Top             =   3240
      Width           =   1200
   End
   Begin VB.TextBox txtnexshe 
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
      Height          =   350
      Left            =   8160
      TabIndex        =   45
      Top             =   2640
      Width           =   1000
   End
   Begin VB.TextBox txtnexcess 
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
      Height          =   350
      Left            =   7080
      TabIndex        =   44
      Top             =   2640
      Width           =   1000
   End
   Begin VB.TextBox txtnexamt 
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
      Height          =   350
      Left            =   6000
      TabIndex        =   43
      Top             =   2640
      Width           =   1000
   End
   Begin VB.TextBox txtcurshe 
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
      Height          =   350
      Left            =   8160
      TabIndex        =   42
      Top             =   2280
      Width           =   1000
   End
   Begin VB.TextBox txtcurcess 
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
      Height          =   350
      Left            =   7080
      TabIndex        =   41
      Top             =   2280
      Width           =   1000
   End
   Begin VB.TextBox txtcuramt 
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
      Height          =   350
      Left            =   6000
      TabIndex        =   40
      Top             =   2280
      Width           =   1000
   End
   Begin VB.TextBox txtplashe 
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
      Height          =   350
      Left            =   8160
      TabIndex        =   39
      Top             =   1920
      Width           =   1000
   End
   Begin VB.TextBox txtplacess 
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
      Height          =   350
      Left            =   7080
      TabIndex        =   38
      Top             =   1920
      Width           =   1000
   End
   Begin VB.TextBox txtplaamt 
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
      Height          =   350
      Left            =   6000
      TabIndex        =   37
      Top             =   1920
      Width           =   1000
   End
   Begin VB.TextBox txtmodshe 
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
      Height          =   350
      Left            =   8160
      TabIndex        =   36
      Top             =   1560
      Width           =   1000
   End
   Begin VB.TextBox txtmodcess 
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
      Height          =   350
      Left            =   7080
      TabIndex        =   35
      Top             =   1560
      Width           =   1000
   End
   Begin VB.TextBox txtmodamt 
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
      Height          =   350
      Left            =   6000
      TabIndex        =   34
      Top             =   1560
      Width           =   1000
   End
   Begin VB.TextBox txtpayshe 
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
      Height          =   350
      Left            =   8160
      TabIndex        =   33
      Top             =   1200
      Width           =   1000
   End
   Begin VB.TextBox txtpaycess 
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
      Height          =   350
      Left            =   7080
      TabIndex        =   32
      Top             =   1200
      Width           =   1000
   End
   Begin VB.TextBox txtpayamt 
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
      Height          =   350
      Left            =   6000
      TabIndex        =   31
      Top             =   1200
      Width           =   1000
   End
   Begin VB.TextBox txtexciseamt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1680
      TabIndex        =   21
      Top             =   4320
      Width           =   1695
   End
   Begin VB.PictureBox dateexcise1 
      Height          =   375
      Left            =   600
      ScaleHeight     =   315
      ScaleWidth      =   1515
      TabIndex        =   19
      Top             =   1440
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   1920
      TabIndex        =   18
      Text            =   "Combo1"
      Top             =   960
      Width           =   1215
   End
   Begin VB.TextBox txtadcrate 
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
      Height          =   350
      Left            =   1680
      TabIndex        =   17
      Top             =   3480
      Width           =   555
   End
   Begin VB.TextBox txtshsrate 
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
      Height          =   350
      Left            =   1680
      TabIndex        =   16
      Top             =   3120
      Width           =   555
   End
   Begin VB.TextBox txtcessrate 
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
      Height          =   350
      Left            =   1680
      TabIndex        =   15
      Top             =   2760
      Width           =   555
   End
   Begin VB.TextBox txtexcrate 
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
      Height          =   350
      Left            =   1680
      TabIndex        =   14
      Top             =   2400
      Width           =   555
   End
   Begin VB.TextBox txtassessable 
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
      Height          =   350
      Left            =   2280
      TabIndex        =   13
      Top             =   2040
      Width           =   1080
   End
   Begin VB.TextBox txtadc 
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
      Height          =   350
      Left            =   2280
      TabIndex        =   12
      Top             =   3480
      Width           =   1080
   End
   Begin VB.TextBox txtshscess 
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
      Height          =   350
      Left            =   2280
      TabIndex        =   11
      Top             =   3120
      Width           =   1080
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
      Height          =   350
      Left            =   2280
      TabIndex        =   10
      Top             =   2760
      Width           =   1080
   End
   Begin VB.TextBox txtexcise 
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
      Height          =   350
      Left            =   2280
      TabIndex        =   9
      Top             =   2400
      Width           =   1080
   End
   Begin VB.TextBox txtinvno 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   960
      Width           =   1215
   End
   Begin SSLProd.datecontrol dateexcise 
      Height          =   375
      Left            =   1680
      TabIndex        =   61
      Top             =   1440
      Width           =   1695
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin VB.Line Line5 
      X1              =   0
      X2              =   9360
      Y1              =   5880
      Y2              =   5880
   End
   Begin VB.Label Label23 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Reason"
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
      Left            =   240
      TabIndex        =   56
      Top             =   5400
      Width           =   1335
   End
   Begin VB.Label Label22 
      BackStyle       =   0  'Transparent
      Caption         =   "Reason Type"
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
      Left            =   240
      TabIndex        =   55
      Top             =   4920
      Width           =   1455
   End
   Begin VB.Line Line4 
      X1              =   0
      X2              =   9360
      Y1              =   4800
      Y2              =   4800
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Qty."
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
      Left            =   3600
      TabIndex        =   49
      Top             =   4320
      Width           =   1695
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "ADC Paid Incomes"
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
      Left            =   3600
      TabIndex        =   48
      Top             =   3960
      Width           =   1575
   End
   Begin VB.Label Label19 
      BackStyle       =   0  'Transparent
      Caption         =   "SHCess Paid Incomes"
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
      Left            =   3600
      TabIndex        =   47
      Top             =   3600
      Width           =   1335
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Cess Paid Incomes"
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
      Left            =   3600
      TabIndex        =   46
      Top             =   3240
      Width           =   1215
   End
   Begin VB.Line Line3 
      X1              =   3480
      X2              =   9360
      Y1              =   3120
      Y2              =   3120
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Capital - Next Year"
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
      Left            =   3600
      TabIndex        =   30
      Top             =   2640
      Width           =   2895
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Capital - Current Year"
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
      Left            =   3600
      TabIndex        =   29
      Top             =   2280
      Width           =   2655
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise PLA Account"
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
      Left            =   3600
      TabIndex        =   28
      Top             =   1920
      Width           =   2655
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Modvat Credit Account"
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
      Left            =   3600
      TabIndex        =   27
      Top             =   1560
      Width           =   2655
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Payable Account"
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
      Left            =   3600
      TabIndex        =   26
      Top             =   1200
      Width           =   2535
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "SHE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8400
      TabIndex        =   25
      Top             =   840
      Width           =   495
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Cess"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7320
      TabIndex        =   24
      Top             =   840
      Width           =   855
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Amount"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6120
      TabIndex        =   23
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Posting"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3840
      TabIndex        =   22
      Top             =   840
      Width           =   1695
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Amt."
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
      TabIndex        =   20
      Top             =   4320
      Width           =   1335
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   3720
      Y1              =   1920
      Y2              =   1920
   End
   Begin VB.Line Line1 
      X1              =   3480
      X2              =   3480
      Y1              =   480
      Y2              =   4800
   End
   Begin VB.Label lbladcrate 
      BackStyle       =   0  'Transparent
      Caption         =   "ADC %"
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
      TabIndex        =   7
      Top             =   3480
      Width           =   1455
   End
   Begin VB.Label lblshsrate 
      BackStyle       =   0  'Transparent
      Caption         =   "SHS Cess %"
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
      TabIndex        =   6
      Top             =   3120
      Width           =   1455
   End
   Begin VB.Label lblcessrate 
      BackStyle       =   0  'Transparent
      Caption         =   "Cess %"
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
      Top             =   2760
      Width           =   1335
   End
   Begin VB.Label lblexcrate 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Rate %"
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
      Top             =   2400
      Width           =   1455
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Assessable Amt."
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
      Left            =   120
      TabIndex        =   3
      Top             =   2040
      Width           =   1815
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Unit"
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
      Left            =   2160
      TabIndex        =   2
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Inv.No."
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
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   1575
   End
   Begin VB.Label lblheading 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Paid (Incomes)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3375
   End
   Begin VB.Shape Shape2 
      BackStyle       =   1  'Opaque
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   9375
   End
   Begin VB.Shape Shape1 
      Height          =   6615
      Left            =   0
      Top             =   0
      Width           =   9375
   End
End
Attribute VB_Name = "excise"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit
    Public msubtype As String
    Public mYearCode As String
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    Public mSno As String
    Public mItemCode As String
    Public mexciseas As String
    Public Event exciseaccept()
    Public Event excisediscard()
    Public mexciseamt As Currency
    
    Dim rsExcise As New ADODB.Recordset
    Dim msqlstr As String
    Dim mcurrdate As String
    Dim mRow As Integer
    Dim mtempaddon As String
    Dim entrymodep As String
    Dim i As Integer

Private Sub cmdaccept_Click()
    If txtinvno.text = "" Then
        MsgBox "Dear " + gUser + ", Please enter excise invoice no.", vbOKOnly + vbInformation
        txtinvno.SetFocus
        Exit Sub
    End If
    RaiseEvent exciseaccept
End Sub
Private Sub cmddiscard_Click()
    RaiseEvent excisediscard
End Sub

Private Sub txtadcrate_LostFocus()
    ExciseCalc
End Sub

Private Sub txtadcrate_Validate(Cancel As Boolean)
    If Val(txtadcrate.text) <> 0 Then txtadc.text = Format(Round(Val(txtexcise.text) * Val(txtadcrate.text) / 100, gsExciseDec), "###########0.0000")
End Sub

Private Sub txtcess_LostFocus()
    ExciseCalc
End Sub

Private Sub txtcessrate_LostFocus()
    ExciseCalc
End Sub

Private Sub txtcessrate_Validate(Cancel As Boolean)
    If Val(txtcessrate.text) <> 0 Then txtcess.text = Format(Round(Val(txtexcise.text) * Val(txtcessrate.text) / 100, gsExciseDec), "###########0.0000")
End Sub

Private Sub txtexcise_LostFocus()
    ExciseCalc
End Sub

Private Sub txtexcrate_LostFocus()
    ExciseCalc
End Sub

Private Sub txtexcrate_Validate(Cancel As Boolean)
    If Val(txtexcrate.text) <> 0 Then txtexcise.text = Format(Round(Val(txtassessable.text) * Val(txtexcrate.text) / 100, gsExciseDec), "###########0.0000")
End Sub

Private Sub txtshscess_LostFocus()
    ExciseCalc
End Sub

Private Sub txtshsrate_LostFocus()
    ExciseCalc
End Sub

Private Sub txtshsrate_Validate(Cancel As Boolean)
    If Val(txtshsrate.text) <> 0 Then txtshscess.text = Format(Round(Val(txtexcise.text) * Val(txtshsrate.text) / 100, gsExciseDec), "###########0.0000")
End Sub

Private Sub UserControl_Resize()
    UserControl.Height = Shape1.Height
    UserControl.Width = Shape1.Width
End Sub

Public Function getdataexcise()
    Call dateexcise.getdate(Date)
    Dim rstrtype As New ADODB.Recordset
    rstrtype.CursorLocation = adUseClient
    rstrtype.Open "select * from doctypes where code='" + mtype + "' and branch='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rstrtype.EOF = False Then
        txtexcrate.text = rstrtype.Fields("excrate")
        txtcessrate.text = rstrtype.Fields("cess")
        txtshsrate.text = rstrtype.Fields("SHECess")
    End If
    rstrtype.Close
End Function

Public Function variabledefine(xYearCode As String, xsubtype As String, xtype As String, xPrefix As String, xsrl As String)
    mYearCode = xYearCode
    msubtype = xsubtype
    mtype = xtype
    mprefix = xPrefix
    msrl = xsrl
End Function

Private Function ExciseCalc()
    If Val(txtexcrate.text) <> 0 And Val(txtexcise.text) = 0 Then txtexcise.text = Format(Round(Val(txtassessable.text) * Val(txtexcrate.text) / 100, gsExciseDec), "###########0.0000")
    If Val(txtcessrate.text) <> 0 And Val(txtcess.text) = 0 Then txtcess.text = Format(Round(Val(txtexcise.text) * Val(txtcessrate.text) / 100, gsExciseDec), "###########0.0000")
    If Val(txtshsrate.text) <> 0 And Val(txtshscess.text) = 0 Then txtshscess.text = Format(Round(Val(txtexcise.text) * Val(txtshsrate.text) / 100, gsExciseDec), "###########0.0000")
    If Val(txtadcrate.text) <> 0 And Val(txtadc.text) = 0 Then txtadc.text = Format(Round(Val(txtexcise.text) * Val(txtadcrate.text) / 100, gsExciseDec), "###########0.0000")
    txtexciseamt.text = Format(Val(txtexcise.text) + Val(txtcess.text) + Val(txtshscess.text) + Val(txtadc.text), "###########0.0000")
    If msubtype = "IC" Then
        txtmodamt.text = Val(txtexcise.text)
        txtmodcess.text = Val(txtcess.text)
        txtmodshe.text = Val(txtshscess.text)
    End If
    mexciseamt = Val(txtexciseamt.text)
End Function

Public Function getassesableamt(xassessableamt As Currency)
    txtassessable.text = xassessableamt
    ExciseCalc
End Function
Public Function SaveData(xYearCode As String, xmaintype As String, xsubtype As String, xtype As String, xPrefix As String, xsrl As String, xtouchvalue As Currency, xqty As Currency, xqty2 As Currency, xbillnumber As String, xtemptable As String, xexciseas As Integer)
    Dim mtariff As String, mTempStock As String
    CnnDatabase.Execute "delete from stockexcise where yearcode='" + xYearCode + "' and Branch='" + gBranch + "' And Type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "'"
    CnnDatabase.Execute "Delete From Ledger where yearcode='" + xYearCode + "' And Branch='" + gBranch + "' and type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "'"
       
    Dim rssales As New ADODB.Recordset
    rssales.CursorLocation = adUseClient
    rssales.Open "select * from Stock Where  yearcode='" + xYearCode + "' and Branch='" + gBranch + "' And Type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' and Qty>0", CnnDatabase, adOpenKeyset, adLockPessimistic
    If rssales.EOF = False Then
        rsExcise.CursorLocation = adUseClient
        rsExcise.Open "select * from stockexcise where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        rssales.MoveFirst
        Do Until rssales.EOF
            With rsExcise
                .AddNew
                'NullValueCheck rsExcise
                .Fields("YearCode") = rssales.Fields("YearCode")
                .Fields("Branch") = rssales.Fields("Branch")
                .Fields("Type") = rssales.Fields("Type")
                .Fields("Prefix") = rssales.Fields("Prefix")
                .Fields("Srl") = rssales.Fields("Srl")
                .Fields("Sno") = rssales.Fields("Sno")
                .Fields("Code") = rssales.Fields("Code")
                .Fields("Qty") = rssales.Fields("Qty")
                .Fields("AssRate") = rssales.Fields("Rate")
                .Fields("AssAmt") = rssales.Fields("amt")
                .Fields("ExcRate") = Val(txtexcrate.text)
                .Fields("ExcAmt") = Round(rssales.Fields("amt") * Val(txtexcrate.text) / 100, 2)
                .Fields("ExcInvNo") = IIf(txtinvno.text <> "", txtinvno.text, IIf(xbillnumber <> "", xbillnumber, ""))
                .Fields("TotExcAmt") = Val(txtexcise.text)
                .Fields("TotExcRate") = Val(txtexcrate.text)
                .Fields("TotAssAmt") = Val(txtassessable.text)
                    'Dim xexciseas As String
                    If FrmSubCont.cmbExciseType.text = "None" Then
                       xexciseas = 0
                    Else
                       xexciseas = 2
                    End If
                .Fields("CessAmt") = Round(!ExcAmt * Val(txtexcrate.text) / 100, 2)
                .Fields("SHECessAmt") = Round(!ExcAmt * Val(txtshsrate.text) / 100, 2)
                
                .Fields("ExciseAs") = xexciseas
                .Fields("MainType") = rssales.Fields("MainType")
                .Fields("SubType") = rssales.Fields("SubType")
                .Fields("DocDate") = rssales.Fields("DocDate")
                .Fields("Excise000009993") = Val(txtexcise.text)
                .Fields("Excise000100000") = 0
                .Fields("Excise000009987") = 0
                .Fields("Excise000009998") = Val(txtexcise.text)
                .Fields("Excise000009995") = 0
                .Fields("Excise000009999") = 0
                .Fields("ECCode") = mexciseas
                .Fields("ExciseRebate") = IIf(chkclaim.Value = 1, 1, 0)
                .Fields("IsNotExcise") = 0
                mtariff = FindValue("select tariff from itemmaster where code='" + rssales.Fields("code") + "'")
                .Fields("Tariff") = IIf(mtariff <> "", mtariff, "")
                .Fields("TouchValue") = rssales.Fields("TouchValue")
                .Fields("Authorise") = rssales.Fields("Authorise")
                .Fields("AuthIds") = rssales.Fields("AuthIds")
                .Fields("Qty2") = rssales.Fields("Qty2")
                .Fields("Unit2") = rssales.Fields("Unit2")
                .Fields("Unit") = rssales.Fields("Unit")
                .Fields("Rate") = rssales.Fields("Rate")
                .Fields("HWSerial") = rssales.Fields("HWSerial")
                .Fields("ExcDate") = dateexcise.mDocDate
                .Fields("TotQty") = xqty
                .Fields("ExciseReason") = IIf(txtreason.text <> "", txtreason.text, "")
                .Fields("ReasonType") = cmbreason.ListIndex
                .Fields("ExcUnits") = ""
                .Fields("RateType") = 0
                .Fields("AmoRate") = 0
                .Fields("cRate") = 0
                .Fields("Cess") = Val(txtcessrate.text)
                .Fields("TotCessAmt") = Val(txtcess.text)
                .Fields("TotCess") = Val(txtcessrate.text)
                .Fields("BEDAmt") = Val(txtexcise.text)
                .Fields("TotBEDAmt") = Val(txtexcise.text)
                .Fields("Excise000009986") = 0
                .Fields("Excise000100006") = 0
                .Fields("MRPRate") = 0
                .Fields("AbtRate") = 0
                .Fields("FirstSno") = rssales.Fields("FirstSno")
                .Fields("AssRateOrg") = 0
                .Fields("QtyEqsn") = ""
                .Fields("Excise000009985") = 0
                .Fields("Excise000100007") = 0
                .Fields("HWSERIAL2") = rssales.Fields("HWSERIAL2")
                .Fields("Excise000009983") = 0
                .Fields("Excise000009984") = 0
                .Fields("SHECess") = Val(txtshsrate.text)
                .Fields("TotSHECess") = Val(txtshsrate.text)
                .Fields("TotSHECessAmt") = Val(txtshscess.text)
                .Fields("ADC") = 0
                .Fields("ADCAmt") = 0
                .Fields("Excise000100010") = 0
                .Fields("TotADC") = 0
                .Fields("TotADCAmt") = 0
                .Fields("Excise000009988") = 0
                .Fields("EnteredBy") = rssales.Fields("EnteredBy")
                .Fields("Excise000009971") = 0
                .Fields("Excise000009972") = 0
                .Fields("Excise000009973") = 0
                .Fields("Excise000009974") = 0
                .Fields("Excise000009975") = 0
                .Fields("Excise000009978") = 0
                .Fields("Excise000009979") = 0
                .Fields("Excise000100011") = 0
                .Fields("Excise000100012") = Val(txtshscess.text)
                .Fields("Excise000100013") = Val(txtcess.text)
                .Update
            End With
            rssales.MoveNext
        Loop
        rsExcise.Close
        'Call nullvalueupdloop("select * from stockexcise where yearcode='" + xYearCode + "' and branch='" + gbranch + "' and type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xSrl + "'")
          
        '000009993  Excise Paid (Incomes)
        '000009998  Excise Modvat Credit A/C
        '000100013  Excise Modvat Cess
        '000100012  Excise Modvat SHECess
        rssales.MoveFirst
        With rsExcise
            .CursorLocation = adUseClient
            .Open "Select * from ledger where 1=2", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
            For i = 0 To 4
                .AddNew
                'NullValueRemove rsExcise
                !Yearcode = xYearCode
                !Branch = gBranch
                !MainType = "PR"
                !SubType = "IC"
                !Type = xtype
                !Prefix = xPrefix
                !srl = xsrl
                !Docdate = rssales!Docdate
                !CurrName = "INR"
                !CurrRate = 1
                !Cheque = ""
                !RecoFlag = ""
                !ClearDate = "01/01/1950"
                !TouchValue = xtouchvalue
                !Authorise = "A00"
                !AuthIds = gUser
                !BillDate = rssales!Docdate
                !BillNo = xbillnumber
                !ValueDate = rssales!Docdate
                !HWSerial = gHWSerial
                !HWSerial2 = gHWSerial2
                !EnteredBy = gUser
                If i = 0 Then
                    !sno = "00001"
                    !Code = "000009993"
                    !Credit = Val(txtexciseamt.text)
                    !Debit = 0
                    !AltCode = "000009998"
                ElseIf i = 1 Then
                    !sno = "00002"
                    !Code = "000009998"
                    !Debit = Val(txtexcise.text)
                    !Credit = 0
                    !AltCode = "000009993"
                ElseIf i = 2 Then
                    !sno = "00003"
                    !Code = "000100013"
                    !Debit = Val(txtcess.text)
                    !Credit = 0
                    !AltCode = "000009993"
                ElseIf i = 3 Then
                    !sno = "00004"
                    !Code = "000100012"
                    !Debit = Val(txtshscess.text)
                    !Credit = 0
                    !AltCode = "000009993"
                ElseIf i = 4 Then
                    !sno = "00005"
                    !Code = "000100014"
                    !Debit = Val(txtadc.text)
                    !Credit = 0
                    !AltCode = "000009993"
                End If
                .Update
            Next
            'Call nullvalueupdloop("select * from Ledger where yearcode='" + xYearCode + "' and branch='" + gbranch + "' and type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xSrl + "'")
        End With
    End If
    rssales.Close
End Function

Public Function getexciseinvno(xinvno As String)
    If txtinvno.text <> "" Then txtinvno.text = xinvno
End Function

Public Function GetEditData(xYearCode As String, xtype As String, xPrefix As String, xsrl As String)
    With rsExcise
        .CursorLocation = adUseClient
        .Open "Select * from StockExcise where YearCode='" + xYearCode + "' And Branch='" + gBranch + "' And  Type='" + xtype + "' And Prefix='" + xPrefix + "' And Srl='" + xsrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            txtexcrate.text = !ExcRate
            txtcessrate.text = !Cess
            txtshsrate.text = !SHECess
            txtexcise.text = !TotExcAmt
            txtcess.text = !TotCessAmt
            txtshscess.text = !TotSHECessAmt
            txtexciseamt.text = !TotExcAmt + !TotCessAmt + !TotSHECessAmt
            txtinvno.text = !ExcInvNo
        End If
        .Close
    End With
End Function

