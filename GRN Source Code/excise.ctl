VERSION 5.00
Begin VB.UserControl Excise 
   BackColor       =   &H00C0FFFF&
   ClientHeight    =   6615
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9375
   ScaleHeight     =   6615
   ScaleWidth      =   9375
   Begin VB.TextBox txtNextAdc 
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
      Height          =   315
      Left            =   6000
      TabIndex        =   53
      Top             =   4320
      Width           =   1200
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
      Left            =   8160
      Style           =   1  'Graphical
      TabIndex        =   61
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
      TabIndex        =   60
      Top             =   6000
      Width           =   975
   End
   Begin VB.TextBox txtreason 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1800
      TabIndex        =   59
      Top             =   5760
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
      TabIndex        =   58
      Top             =   5280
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
      TabIndex        =   55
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
      TabIndex        =   54
      Top             =   4680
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
      Height          =   315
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
      Top             =   4080
      Width           =   1695
   End
   Begin nApplication.datecontrol dateexcise 
      Height          =   375
      Left            =   1680
      TabIndex        =   19
      Top             =   1440
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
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
      Left            =   120
      MaxLength       =   25
      TabIndex        =   8
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "ADC Next Year"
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
      TabIndex        =   62
      Top             =   4320
      Width           =   1575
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
      TabIndex        =   57
      Top             =   5760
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
      TabIndex        =   56
      Top             =   5280
      Width           =   1455
   End
   Begin VB.Line Line4 
      X1              =   0
      X2              =   9360
      Y1              =   5160
      Y2              =   5160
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
      Top             =   4680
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
      Top             =   4080
      Width           =   1335
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   3480
      Y1              =   1920
      Y2              =   1920
   End
   Begin VB.Line Line1 
      X1              =   3480
      X2              =   3480
      Y1              =   480
      Y2              =   5160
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
Attribute VB_Name = "Excise"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
    Public msubtype As String
    Public mYearCode As String
    Public mType As String
    Public mprefix As String
    Public msrl As String
    Public mSno As String
    Public mItemCode As String
    Public mexciseas As String
    Public Event exciseaccept()
    Public Event excisediscard()
    Public mexciseamt As Currency
    Public ExcisePost As String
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
    'Added for Bill Number Length  By Ritesh on 01-Feb-2012
    If Len(txtinvno.text) > 25 Then
        txtinvno.SetFocus
        MsgBox "Dear " + gUser + ", Inv no's length is too long", vbOKOnly + vbInformation
        Exit Sub
    End If
    If ExcisePost = "3" Then
        If Val(txtNextAdc.text) + Val(Text29.text) <> Val(txtadc.text) Then
            txtNextAdc.SetFocus
            MsgBox "Dear " + gUser + ",Adc Amount not match", vbOKOnly + vbInformation
            Exit Sub
        End If
        If Val(txtcuramt.text) + Val(txtnexamt.text) <> Val(txtexcise.text) Then
            txtnexamt.SetFocus
            MsgBox "Dear " + gUser + ",Excise Bed Amount not match total BED amount", vbOKOnly + vbInformation
            Exit Sub
        End If
        
        If Val(txtcurcess.text) + Val(txtnexcess.text) <> Val(txtcess.text) Then
            txtnexcess.SetFocus
            MsgBox "Dear " + gUser + ",Excise Cess Amount not match total Cess amount", vbOKOnly + vbInformation
            Exit Sub
        End If
        
        If Val(txtcurshe.text) + Val(txtnexshe.text) <> Val(txtshscess.text) Then
            txtnexshe.SetFocus
            MsgBox "Dear " + gUser + ",Excise Shecess Amount not match total Shecess amount", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    RaiseEvent exciseaccept
    
End Sub

Private Sub cmddiscard_Click()
    RaiseEvent excisediscard
End Sub


Private Sub txtadc_LostFocus()
    ExciseCalc
End Sub

Private Sub txtadcrate_LostFocus()
    ExciseCalc
End Sub

Private Sub txtadcrate_Validate(Cancel As Boolean)
    If Val(txtadcrate.text) <> 0 Then txtadc.text = Format(Round(Val(txtassessable.text) * Val(txtadcrate.text) / 100, gsExciseDec), "###########0.0000")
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
    rstrtype.Open "Select * from doctypes where code='" + mType + "' and branch='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rstrtype.EOF = False Then
        txtexcrate.text = rstrtype.Fields("excrate")
        txtcessrate.text = rstrtype.Fields("cess")
        txtshsrate.text = rstrtype.Fields("SHECess")
        ExcisePost = rstrtype.Fields("DftExcPost")
    End If
    rstrtype.Close
End Function

Public Function variabledefine(xyearcode As String, xsubtype As String, xtype As String, xprefix As String, xsrl As String)
    mYearCode = xyearcode
    msubtype = xsubtype
    mType = xtype
    mprefix = xprefix
    msrl = xsrl
End Function
Public Function ExciseCalc()
    'txtassessable.Text = frmpurchase.txtamt1.Text
    If Val(txtassessable.text) = 0 Then txtassessable.text = Val(frmpurchase.GridCharges.TextMatrix(1, 1))
    If Val(txtexcrate.text) <> 0 And Val(txtexcise.text) = 0 Then txtexcise.text = Format(Round(Val(txtassessable.text) * Val(txtexcrate.text) / 100, gsExciseDec), "###########0.0000")
    If Val(txtcessrate.text) <> 0 And Val(txtcess.text) = 0 Then txtcess.text = Format(Round(Val(txtexcise.text) * Val(txtcessrate.text) / 100, gsExciseDec), "###########0.0000")
    If Val(txtshsrate.text) <> 0 And Val(txtshscess.text) = 0 Then txtshscess.text = Format(Round(Val(txtexcise.text) * Val(txtshsrate.text) / 100, gsExciseDec), "###########0.0000")
    'Made changes for Knack on 28-Apr-2012
    'If Val(txtassessable.Text) <> 0 Then txtassessable.Text = txtassessable.Text
    If Val(txtadcrate.text) <> 0 And Val(txtadc.text) = 0 Then txtadc.text = Format(Round(Val(txtassessable.text) * Val(txtadcrate.text) / 100, gsExciseDec), "###########0.0000")
    
    txtexciseamt.text = Format(Val(txtexcise.text) + Val(txtcess.text) + Val(txtshscess.text) + Val(txtadc.text), "###########0.0000")
    
    'Made changes for Knack 03-Aug-2012
    
    If msubtype = "IC" And ExcisePost = "3" Then
        txtcuramt.text = Round(Val(txtexcise.text) / 2, 0)
        txtnexamt = Round(Val(txtexcise.text) / 2, 0)
        txtcurcess.text = Round(Val(txtcess.text) / 2, 0)
        txtnexcess.text = Round(Val(txtcess.text) / 2, 0)
        txtcurshe.text = Round(Val(txtshscess.text) / 2, 0)
        txtnexshe.text = Round(Val(txtshscess.text) / 2, 0)
        Text29.text = Round(Val(txtadc.text) / 2, 0)
        txtNextAdc.text = Round(Val(txtadc.text) / 2, 0)
    Else
        txtmodamt.text = Val(txtexcise.text)
        txtmodcess.text = Val(txtcess.text)
        txtmodshe.text = Val(txtshscess.text)
        'Made changes for Knack 28-Apr-2012
        Text29.text = Val(txtadc.text)
    End If
    mexciseamt = Val(txtexciseamt.text)
    Text30.text = frmpurchase.lblmfg.Caption
End Function
Public Function getassesableamt(xassessableamt As Currency)
    If frmpurchase.cmbexciseper.text <> "None" Then
        If Val(txtassessable.text) = 0 Then
            txtassessable.text = xassessableamt
            ExciseCalc
        End If
    End If
End Function

Public Function SaveData(xyearcode As String, xmaintype As String, xsubtype As String, xtype As String, xprefix As String, xsrl As String, xtouchvalue As Currency, xqty As Currency, xqty2 As Currency, xbillnumber As String, xtemptable As String, xexciseas As Integer)
    Dim mtariff As String
    CnnDatabase.Execute "delete from stockexcise where yearcode='" + xyearcode + "' and Branch='" + gBranch + "' And Type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "'"
    CnnDatabase.Execute "Delete From Ledger where yearcode='" + xyearcode + "' And Branch='" + gBranch + "' and type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "'"
       
    Dim rssales As New ADODB.Recordset
    
    rssales.CursorLocation = adUseClient
    rssales.Open "select * from " + xtemptable, CnnDatabase, adOpenKeyset, adLockPessimistic
    If rssales.EOF = False Then
        rsExcise.CursorLocation = adUseClient
        rsExcise.Open "select * from stockexcise where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        rssales.MoveFirst
        Do Until rssales.EOF
            With rsExcise
                .AddNew
                NullValueChange rsExcise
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
                .Fields("CessAmt") = Val(txtcess.text)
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
                .Fields("SHECessAmt") = Val(txtshscess.text)
                .Fields("TotSHECess") = Val(txtshsrate.text)
                .Fields("TotSHECessAmt") = Val(txtshscess.text)
                .Fields("ADC") = Val(txtadcrate.text)
                .Fields("ADCAmt") = Val(txtadc.text)
                .Fields("Excise000100010") = 0
                .Fields("TotADC") = Val(txtadcrate.text)
                .Fields("TotADCAmt") = Val(txtadc.text)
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
            .Open "Select * From Ledger Where 1=2", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
            'For Capital Posting
        If ExcisePost = "3" Then
            For i = 0 To 8
               If i = 0 And Val(txtexciseamt.text) <> 0 Then
                     .AddNew
                    NullValueChange rsExcise
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    !sno = "00001"
                    !Code = "000009993"
                    !Credit = Val(txtexciseamt.text)
                    !Debit = 0
                    !AltCode = "000009995"
                    .Update
                ElseIf i = 1 And Val(txtcuramt.text) <> 0 Then
                    .AddNew
                    NullValueChange rsExcise
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    !sno = "00002"
                    !Code = "000009995"
                    !Debit = Val(txtcuramt.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    .Update
                ElseIf i = 2 And Val(txtcurcess.text) <> 0 Then
                     .AddNew
                    NullValueChange rsExcise
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    !sno = "00003"
                    !Code = "000009971"
                    !Debit = Val(txtcurcess.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    .Update
                ElseIf i = 3 And Val(txtcurshe.text) <> 0 Then
                     .AddNew
                    NullValueChange rsExcise
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    !sno = "00004"
                    !Code = "000009972"
                    !Debit = Val(txtcurshe.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    .Update
                ElseIf i = 4 And Val(Text29.text) <> 0 Then
                     .AddNew
                    NullValueChange rsExcise
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    !sno = "00005"
                    !Code = "000009988"
                    !Debit = Val(Text29.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    .Update
                ElseIf i = 5 And Val(txtnexamt.text) <> 0 Then
                     .AddNew
                    NullValueChange rsExcise
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    !sno = "00006"
                    !Code = "000009973"
                    !Debit = Val(txtnexamt.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    .Update
                ElseIf i = 6 And Val(txtnexcess.text) <> 0 Then
                     .AddNew
                    NullValueChange rsExcise
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    !sno = "00007"
                    !Code = "000009975"
                    !Debit = Val(txtnexcess.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    .Update
                ElseIf i = 7 And Val(txtnexshe.text) <> 0 Then
                     .AddNew
                    NullValueChange rsExcise
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    !sno = "00008"
                    !Code = "000009974"
                    !Debit = Val(txtnexshe.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    .Update
                ElseIf i = 8 And Val(txtNextAdc.text) <> 0 Then
                     .AddNew
                    NullValueChange rsExcise
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    !sno = "00009"
                    !Code = "075101956"
                    !Debit = Val(txtNextAdc.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    .Update
                End If
            Next
       Else
            For i = 0 To 4
                
                If i = 0 And Val(txtexciseamt.text) <> 0 Then
                    .AddNew
                    NullValueChange rsExcise
                    !sno = "00001"
                    !Code = "000009993"
                    !Credit = Val(txtexciseamt.text)
                    !Debit = 0
                    !AltCode = "000009998"
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    .Update
                ElseIf i = 1 And Val(txtexcise.text) <> 0 Then
                    .AddNew
                    NullValueChange rsExcise
                    !sno = "00002"
                    !Code = "000009998"
                    !Debit = Val(txtexcise.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    .Update
                ElseIf i = 2 And Val(txtcess.text) <> 0 Then
                    .AddNew
                    NullValueChange rsExcise
                    !sno = "00003"
                    !Code = "000100013"
                    !Debit = Val(txtcess.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    .Update
                ElseIf i = 3 And Val(txtshscess.text) <> 0 Then
                    .AddNew
                    NullValueChange rsExcise
                    !sno = "00004"
                    !Code = "000100012"
                    !Debit = Val(txtshscess.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    .Update
                ElseIf i = 4 And Val(txtadc.text) <> 0 Then
                    .AddNew
                    NullValueChange rsExcise
                    !sno = "00005"
                    !Code = "000100014"
                    !Debit = Val(txtadc.text)
                    !Credit = 0
                    !AltCode = "000009993"
                    !YearCode = xyearcode
                    !Branch = gBranch
                    !MainType = "PR"
                    !SubType = "IC"
                    !Type = xtype
                    !Prefix = xprefix
                    !Srl = xsrl
                    !DocDate = rssales!DocDate
                    !CurrName = frmpurchase.LblCurrName.Caption
                    !CurrRate = Val(frmpurchase.LBLCURRATE.text)
                    !Cheque = ""
                    !RecoFlag = ""
                    !ClearDate = "01/01/1950"
                    !TouchValue = xtouchvalue
                    If frmpurchase.mAuthoReq = "True" Then
                        !Authorise = "N00"
                    Else
                        !Authorise = "A00"
                    End If
                    !AuthIds = gUser
                    !BillDate = rssales!DocDate
                    !BillNo = xbillnumber
                    !ValueDate = rssales!DocDate
                    !HWSerial = gHWSerial
                    !HWSERIAL2 = gHWSerial2
                    !EnteredBy = gUser
                    .Update
                End If
            Next
       End If
            'Call nullvalueupdloop("select * from Ledger where yearcode='" + xYearCode + "' and branch='" + gbranch + "' and type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xSrl + "'")
       End With
    End If
    rssales.Close
End Function

Public Function getexciseinvno(xinvno As String)
    If txtinvno.text <> "" Then txtinvno.text = xinvno
End Function

Public Function GetEditData(xyearcode As String, xtype As String, xprefix As String, xsrl As String)
    With rsExcise
        .CursorLocation = adUseClient
        .Open "Select * from StockExcise where YearCode='" + xyearcode + "' And Branch='" + gBranch + "' And  Type='" + xtype + "' And Prefix='" + xprefix + "' And Srl='" + xsrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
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

