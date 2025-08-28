VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmBonus 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Bonus Entry"
   ClientHeight    =   9510
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12825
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
   MDIChild        =   -1  'True
   Picture         =   "FrmBonus.frx":0000
   ScaleHeight     =   9510
   ScaleWidth      =   12825
   Begin VB.ComboBox CmbPerd 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   4560
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   73
      Top             =   1080
      Width           =   4095
   End
   Begin EmployeeFullnFinal.printdoc printdoc1 
      Height          =   4005
      Left            =   4080
      TabIndex        =   68
      Top             =   2640
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   7064
   End
   Begin VB.TextBox TxtMarBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   64
      Top             =   8400
      Width           =   1575
   End
   Begin VB.TextBox TxtFebBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   63
      Top             =   7920
      Width           =   1575
   End
   Begin VB.TextBox TxtJanBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   62
      Top             =   7440
      Width           =   1575
   End
   Begin VB.TextBox TxtDecbasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   61
      Top             =   6960
      Width           =   1575
   End
   Begin VB.TextBox TxtNovBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   60
      Top             =   6480
      Width           =   1575
   End
   Begin VB.TextBox txtOctBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   59
      Top             =   6000
      Width           =   1575
   End
   Begin VB.TextBox TxtSepBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   58
      Top             =   5520
      Width           =   1575
   End
   Begin VB.TextBox TxtAugBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   57
      Top             =   5040
      Width           =   1575
   End
   Begin VB.TextBox TxtJulyBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   56
      Top             =   4560
      Width           =   1575
   End
   Begin VB.TextBox TxtJuneBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   55
      Top             =   4080
      Width           =   1575
   End
   Begin VB.TextBox txtMayBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   54
      Top             =   3600
      Width           =   1575
   End
   Begin VB.TextBox TxtAprBasic 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4080
      Locked          =   -1  'True
      TabIndex        =   53
      Top             =   3120
      Width           =   1575
   End
   Begin VB.TextBox txtMarDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   52
      Top             =   8400
      Width           =   735
   End
   Begin VB.TextBox TxtFebDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   51
      Top             =   7920
      Width           =   735
   End
   Begin VB.TextBox TxtJanDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   50
      Top             =   7440
      Width           =   735
   End
   Begin VB.TextBox txtDecDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   49
      Top             =   6960
      Width           =   735
   End
   Begin VB.TextBox txtNovDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   48
      Top             =   6480
      Width           =   735
   End
   Begin VB.TextBox TxtOctDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   47
      Top             =   6000
      Width           =   735
   End
   Begin VB.TextBox TxtSepDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   46
      Top             =   5520
      Width           =   735
   End
   Begin VB.TextBox TxtAugDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   45
      Top             =   5040
      Width           =   735
   End
   Begin VB.TextBox txtJulyDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   44
      Top             =   4560
      Width           =   735
   End
   Begin VB.TextBox TxtJunDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   43
      Top             =   4080
      Width           =   735
   End
   Begin VB.TextBox TxtMayDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   42
      Top             =   3600
      Width           =   735
   End
   Begin VB.TextBox txtAprDays 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2160
      Locked          =   -1  'True
      TabIndex        =   41
      Top             =   3120
      Width           =   735
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   3255
      Left            =   3000
      TabIndex        =   18
      Top             =   10320
      Visible         =   0   'False
      Width           =   11055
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
         Left            =   0
         TabIndex        =   28
         Top             =   600
         Visible         =   0   'False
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
         Left            =   9960
         TabIndex        =   27
         Top             =   1200
         Visible         =   0   'False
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
         Left            =   8280
         TabIndex        =   26
         Top             =   1200
         Visible         =   0   'False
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
         Left            =   5640
         TabIndex        =   25
         Top             =   1200
         Visible         =   0   'False
         Width           =   1095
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
         Left            =   4080
         TabIndex        =   24
         Top             =   1200
         Visible         =   0   'False
         Width           =   1335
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
         Left            =   1560
         TabIndex        =   23
         Top             =   1200
         Visible         =   0   'False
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
         Left            =   0
         TabIndex        =   22
         Top             =   1200
         Visible         =   0   'False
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
         Left            =   9960
         TabIndex        =   21
         Top             =   840
         Visible         =   0   'False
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
         Left            =   8280
         TabIndex        =   20
         Top             =   840
         Visible         =   0   'False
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
         Left            =   5640
         TabIndex        =   19
         Top             =   840
         Visible         =   0   'False
         Width           =   2460
      End
   End
   Begin VB.ComboBox CmbParty 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   1800
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   660
      Width           =   7455
   End
   Begin VB.ComboBox CmbComp 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   4215
   End
   Begin VB.ComboBox CmbBranch 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   6960
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   2295
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   11355
      TabIndex        =   69
      Top             =   1680
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmBonus.frx":E487C6
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   7803170
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   10245
      TabIndex        =   70
      Top             =   1680
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmBonus.frx":E48D20
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   7803170
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   9120
      TabIndex        =   71
      Top             =   1680
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmBonus.frx":E4927A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   7803170
   End
   Begin XButtons.XButton CmdGenerate 
      Height          =   465
      Left            =   8040
      TabIndex        =   72
      Top             =   1680
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "Generate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   7803170
   End
   Begin VB.Label LblActualBonus 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL"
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
      Left            =   10320
      TabIndex        =   67
      Top             =   8880
      Width           =   615
   End
   Begin VB.Label LblCalBonus 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL"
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
      Left            =   6840
      TabIndex        =   66
      Top             =   8880
      Width           =   615
   End
   Begin VB.Label LblTot 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL"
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
      Left            =   4440
      TabIndex        =   65
      Top             =   8955
      Width           =   615
   End
   Begin VB.Line Line10 
      X1              =   0
      X2              =   12600
      Y1              =   9360
      Y2              =   9360
   End
   Begin VB.Line Line9 
      X1              =   0
      X2              =   12600
      Y1              =   8760
      Y2              =   8760
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   12600
      Y1              =   2280
      Y2              =   2280
   End
   Begin VB.Line Line8 
      X1              =   12600
      X2              =   12600
      Y1              =   2280
      Y2              =   9360
   End
   Begin VB.Line Line7 
      X1              =   8640
      X2              =   8640
      Y1              =   2280
      Y2              =   9360
   End
   Begin VB.Line Line6 
      X1              =   5880
      X2              =   5880
      Y1              =   2280
      Y2              =   9360
   End
   Begin VB.Line Line5 
      X1              =   0
      X2              =   0
      Y1              =   2280
      Y2              =   9360
   End
   Begin VB.Line Line4 
      X1              =   3840
      X2              =   3840
      Y1              =   2280
      Y2              =   9360
   End
   Begin VB.Line Line3 
      X1              =   1560
      X2              =   1560
      Y1              =   2280
      Y2              =   9360
   End
   Begin VB.Label LblMarMon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "MARCH"
      Height          =   210
      Left            =   375
      TabIndex        =   40
      Top             =   8400
      Width           =   615
   End
   Begin VB.Label LblFebMon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "FEBRUARY"
      Height          =   210
      Left            =   240
      TabIndex        =   39
      Top             =   7920
      Width           =   885
   End
   Begin VB.Label LblJanMon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "JANUARY"
      Height          =   210
      Left            =   285
      TabIndex        =   38
      Top             =   7440
      Width           =   795
   End
   Begin VB.Label LblDecMon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "DECEMBER"
      Height          =   210
      Left            =   225
      TabIndex        =   37
      Top             =   6960
      Width           =   915
   End
   Begin VB.Label lblNovmon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "NOVEMBER"
      Height          =   210
      Left            =   210
      TabIndex        =   36
      Top             =   6480
      Width           =   945
   End
   Begin VB.Label lblOctmon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "OCTOBER"
      Height          =   210
      Left            =   270
      TabIndex        =   35
      Top             =   6000
      Width           =   825
   End
   Begin VB.Label lblSeptMon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "SEPTEMBER"
      Height          =   210
      Left            =   180
      TabIndex        =   34
      Top             =   5520
      Width           =   1005
   End
   Begin VB.Label lblAugMon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "AUGUST"
      Height          =   210
      Left            =   315
      TabIndex        =   33
      Top             =   5040
      Width           =   735
   End
   Begin VB.Label lblJulyMon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "JULY"
      Height          =   210
      Left            =   465
      TabIndex        =   32
      Top             =   4560
      Width           =   435
   End
   Begin VB.Label lblJunMon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "JUNE"
      Height          =   210
      Left            =   465
      TabIndex        =   31
      Top             =   4080
      Width           =   435
   End
   Begin VB.Label lblMayMon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "MAY"
      Height          =   210
      Left            =   480
      TabIndex        =   30
      Top             =   3600
      Width           =   405
   End
   Begin VB.Label lblAprMon 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "APRIL"
      Height          =   210
      Left            =   435
      TabIndex        =   29
      Top             =   3120
      Width           =   495
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   12600
      Y1              =   3000
      Y2              =   3000
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "IF VALUE MORE THEN 3500 THEN COUNT MININUM 3500 IF VALUE BELOW 3500 THEN COUNT ACTUAL"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   9000
      TabIndex        =   17
      Top             =   2400
      Width           =   3255
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "BONOUS VALUE 8.33% OF TOTAL PF BASIC"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   6240
      TabIndex        =   16
      Top             =   2400
      Width           =   2175
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL BASIC"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4320
      TabIndex        =   15
      Top             =   2400
      Width           =   1695
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL DAY AS PER SALARY SHEET"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   1920
      TabIndex        =   14
      Top             =   2400
      Width           =   1695
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "MONTH"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   13
      Top             =   2520
      Width           =   975
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Period"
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
      TabIndex        =   12
      Top             =   1080
      Width           =   1095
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
      Left            =   240
      TabIndex        =   11
      Top             =   660
      Width           =   1455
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
      Left            =   6120
      TabIndex        =   10
      Top             =   240
      Width           =   855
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
      Left            =   240
      TabIndex        =   9
      Top             =   240
      Width           =   855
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
      Left            =   240
      TabIndex        =   8
      Top             =   1080
      Width           =   1215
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
      Left            =   1800
      TabIndex        =   7
      Top             =   1080
      Width           =   600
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
      Left            =   3000
      TabIndex        =   6
      Top             =   1080
      Visible         =   0   'False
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
      Left            =   4320
      TabIndex        =   5
      Top             =   1080
      Visible         =   0   'False
      Width           =   6495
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
      Left            =   240
      TabIndex        =   4
      Top             =   1440
      Width           =   1215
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
      Left            =   1800
      TabIndex        =   3
      Top             =   1440
      Width           =   2280
   End
End
Attribute VB_Name = "FrmBonus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ICode As String, gKnack As String, gArt As String
Public PGroup As String, mRec As New ADODB.Recordset
Public msqlstrprint As String

Private Sub CmbBranch_Click()
    Dim mRs As New ADODB.Recordset
    mRs.Open "Select Empid as Code,EName+' '+EFName+' '+ESName as Name From Employee Where Branch ='" + CmbBranch.text + "' And Status='W' Order By Name", cnndatabase, adOpenDynamic, adLockReadOnly
    CmbParty.Clear
    Do While mRs.EOF <> True
        CmbParty.AddItem mRs!Name + "-" + mRs!Code
        mRs.MoveNext
    Loop
    mRs.Close
    
            'Dim mRs As New ADODB.Recordset
mRs.Open "Select StartDate,lastDate From " + mnTfatSet + ".dbo.TfatPerd Where Code='" & Mid(CmbComp.text, 1, 3) & "' Order by 1", cnndatabase, adOpenDynamic, adLockReadOnly
CmbPerd.Clear
Do While mRs.EOF <> True
    CmbPerd.AddItem Format(mRs.Fields(0), "DD-MMM-YYYY") + " TO " + Format(mRs.Fields(1), "DD-MMM-YYYY")
    mRs.MoveNext
Loop
mRs.Close

End Sub

Private Sub CmbComp_Click()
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
    lblEmpid.Caption = Right(CmbParty.text, 6)
End Sub

Private Sub CmdGenerate_Click()
    
    If CmbBranch.text = "" Then Exit Sub
    Dim mFromdate As String, mToDate As String
    mFromdate = Left(CmbPerd.text, 11)
    mToDate = Right(CmbPerd.text, 11)
    
    Dim ABC As New ADODB.Recordset
    Dim mAc As String
    mAc = CmbPerd.text
    
    If FindValue("Select EMPID From BonusEntry Where Branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And BonusPeriod = '" + mAc + "'") <> "" Then
    ABC.Open "Select * From BonusEntry Where Branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And BonusPeriod = '" + mAc + "'", cnndatabase, adOpenDynamic, adLockReadOnly
    
    If ABC.EOF <> True Then
            lblEmpid.Caption = ABC!EmpID
            '!BonusPeriod = mAc
            txtAprDays.text = ABC!AprDays
            TxtMayDays.text = ABC!MaYDays
            TxtJunDays.text = ABC!JuneDays
            txtJulyDays.text = ABC!JulyDays
            TxtAugDays.text = ABC!AugDays
            TxtSepDays.text = ABC!SeptDays
            TxtOctDays.text = ABC!OctDays
            txtNovDays.text = ABC!NovDays
            txtDecDays.text = ABC!DecDays
            TxtJanDays.text = ABC!JanDays
            TxtFebDays.text = ABC!FebDays
            txtMarDays.text = ABC!MarDays
            TxtAprBasic.text = ABC!AprBasic
            txtMayBasic.text = ABC!MaYBasic
            TxtJuneBasic.text = ABC!JuneBasic
            TxtJulyBasic.text = ABC!JulyBasic
            TxtAugBasic.text = ABC!AugBasic
            TxtSepBasic.text = ABC!SeptBasic
            txtOctBasic.text = ABC!OctBasic
            TxtNovBasic.text = ABC!NovBasic
            TxtDecbasic.text = ABC!DecBasic
            TxtJanBasic.text = ABC!JanBasic
            TxtFebBasic.text = ABC!FebBasic
            TxtMarBasic.text = ABC!MarBasic
            LblTot.Caption = Val(ABC!TotBasic)
            LblCalBonus.Caption = Val(ABC!BonusCal)
            LblActualBonus.Caption = Val(ABC!BOnusActual)
            lblLocation.Caption = Val(ABC!Location)
    Else
            txtAprDays.text = ""
            TxtMayDays.text = ""
            TxtJunDays.text = ""
            txtJulyDays.text = ""
            TxtAugDays.text = ""
            TxtSepDays.text = ""
            TxtOctDays.text = ""
            txtNovDays.text = ""
            txtDecDays.text = ""
            TxtJanDays.text = ""
            TxtFebDays.text = ""
            txtMarDays.text = ""
            TxtAprBasic.text = ""
            txtMayBasic.text = ""
            TxtJunBasic.text = ""
            TxtJulyBasic.text = ""
            TxtAugBasic.text = ""
            TxtSepBasic.text = ""
            txtOctBasic.text = ""
            TxtNovBasic.text = ""
            TxtDecbasic.text = ""
            TxtJanBasic.text = ""
            TxtFebBasic.text = ""
            TxtMarBasic.text = ""
            LblTot.Caption = ""
            LblCalBonus.Caption = ""
            LblActualBonus.Caption = ""
            'lblLocation.Caption = ""
    
    End If
    Else
    ABC.Open "Select Employee.Empid as Id,* from Employee left outer join AddonMas On Employee.Empid = AddonMas.Empid  Where Employee.Empid = '" + lblEmpid.Caption + "' And branch = '" + CmbBranch.text + "'", cnndatabase, adOpenDynamic, adLockReadOnly
    If ABC.EOF <> True Then
                Dim mparty As String
                 Dim mComp As String
                 mComp = Mid(CmbComp.text, 5, Len(CmbComp.text) - 1)
                 mparty = Left(CmbParty.text, Len(CmbParty.text) - 7)
                 
                 'lblGSalary.Caption = ABC!BASIC
                 'lblBasic.Caption = Val(ABC!BASIC) * 40 / 100
                  
                 lblEmpid.Caption = ABC!ID
                 'lblDate.Caption = Format(Now, "DD/MM/YYYY")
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
                 lblDOJ.Caption = Format(ABC!DOJ, "DD/MM/YYYY")
                 lblDOL.Caption = Format(ABC!DOl, "DD/MM/YYYY")
    End If
    ABC.Close
    
    Dim mStr As String
    mStr = " Select  Monthly.Empid,  EName+' '+Efname+' '+Esname as EmpName,DATENAME(M,Mondate) as Mname," _
           & "         Monthly.Presentday, Sum(ALLAMT1) as Basic,Cast (' ' as varchar(15)) as A ,cast (' ' as varchar(15)) as B from MOnthly" _
           & "         Inner Join Employee on monthly.Empid = Employee.Empid" _
           & "         Where Mondate Between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "' And EName+' '+EFName+' '+ESName+'-'+ Monthly.Empid = '" + CmbParty.text + "'" _
           & "         Group By Monthly.Empid,Datename(M,Mondate),Mondate ,Employee.EName,EFName,ESName,MOnthly.Presentday" _
           & "         Order By Monthly.Mondate"
  
    ABC.Open mStr, cnndatabase, adOpenDynamic, adLockReadOnly
    
            txtAprDays.text = ""
            TxtMayDays.text = ""
            TxtJunDays.text = ""
            txtJulyDays.text = ""
            TxtAugDays.text = ""
            TxtSepDays.text = ""
            TxtOctDays.text = ""
            txtNovDays.text = ""
            txtDecDays.text = ""
            TxtJanDays.text = ""
            TxtFebDays.text = ""
            txtMarDays.text = ""
            TxtAprBasic.text = ""
            txtMayBasic.text = ""
            TxtJuneBasic.text = ""
            TxtJulyBasic.text = ""
            TxtAugBasic.text = ""
            TxtSepBasic.text = ""
            txtOctBasic.text = ""
            TxtNovBasic.text = ""
            TxtDecbasic.text = ""
            TxtJanBasic.text = ""
            TxtFebBasic.text = ""
            TxtMarBasic.text = ""
            LblTot.Caption = ""
            LblCalBonus.Caption = ""
            LblActualBonus.Caption = ""
            
            
    If ABC.EOF <> True Then
        Do While ABC.EOF <> True
            If ABC!mname = "April" Then
                txtAprDays.text = Val(ABC!Presentday)
                TxtAprBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "May" Then
                TxtMayDays.text = Val(ABC!Presentday)
                txtMayBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "June" Then
                TxtJunDays.text = Val(ABC!Presentday)
                TxtJuneBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "July" Then
                txtJulyDays.text = Val(ABC!Presentday)
                TxtJulyBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "August" Then
                TxtAugDays.text = Val(ABC!Presentday)
                TxtAugBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "September" Then
                TxtSepDays.text = Val(ABC!Presentday)
                TxtSepBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "October" Then
                TxtOctDays.text = Val(ABC!Presentday)
                txtOctBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "November" Then
                txtNovDays.text = Val(ABC!Presentday)
                TxtNovBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "December" Then
                txtDecDays.text = Val(ABC!Presentday)
                TxtDecbasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "January" Then
                TxtJanDays.text = Val(ABC!Presentday)
                TxtJanBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "February" Then
                TxtFebDays.text = Val(ABC!Presentday)
                TxtFebBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            ElseIf ABC!mname = "March" Then
                txtMarDays.text = Val(ABC!Presentday)
                TxtMarBasic.text = IIf(Val(ABC!Basic) > 15000, 15000, Val(ABC!Basic))
            End If
        ABC.MoveNext
        Loop
    End If
    ABC.Close
  End If
    Gettot
End Sub
Private Function Gettot()
    LblTot.Caption = Val(TxtAprBasic.text) + Val(txtMayBasic.text) + Val(TxtJuneBasic.text) + Val(TxtJulyBasic.text)
    LblTot.Caption = Val(LblTot.Caption) + Val(TxtAugBasic.text) + Val(TxtSepBasic.text) + Val(txtOctBasic.text) + Val(TxtNovBasic.text) + Val(TxtDecbasic.text)
    LblTot.Caption = Val(LblTot.Caption) + Val(TxtJanBasic.text) + Val(TxtFebBasic.text) + Val(TxtMarBasic.text)
    LblCalBonus.Caption = Round(Val(LblTot.Caption) * 8.33 / 100, 0)
    LblActualBonus.Caption = IIf(Val(LblCalBonus.Caption) > 3500, 3500, Val(LblCalBonus.Caption))
End Function

Private Sub cmdPrint_Click()
    cmdSave.Enabled = False
    printdoc1.gnTfatSet = mnTfatSet
    printdoc1.getdesigndata "Bonus"
    printdoc1.Top = (Me.Height - printdoc1.Height) / 2
    printdoc1.Left = (Me.Width - printdoc1.Width) / 2
    printdoc1.Visible = True

End Sub

Private Sub cmdSave_Click()
    If CmbBranch.text = "" Then
        MsgBox "Branch not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If Val(LblActualBonus.Caption) = 0 Then
        MsgBox "Actual Bonus not allow Blank", vbOKOnly + vbInformation
        Exit Sub
    End If

'    Dim mDif As String
'    mDif = DateDiff("d", Format(lblDOJ.Caption, "DD/MM/YYYY"), Format(lblDOL.Caption, "DD/MM/YYYY"))
'
'    If mDif < 182 Then
'        MsgBox "Not Applicable for Bonus", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    
    Dim mAc As String
    'mAc = CStr(Format(Fromdate, "DD/MM/YYYY")) + " To " + CStr(Format(ToDate, "DD/MM/YYYY"))
    'Dim mAc As String
    mAc = CmbPerd.text
    
    If FindValue("Select Empid from BonusEntry Where Branch = '" + CmbBranch.text + "' And EMpid ='" + lblEmpid.Caption + "' And BonusPeriod = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From BonusEntry Where Branch = '" + CmbBranch.text + "' And EMpid ='" + lblEmpid.Caption + "'  And BonusPeriod = '" + mAc + "'"
    End If
        Dim mRs As New ADODB.Recordset
        OpenRsAdd mRs, "BOnusentry", ""
        With mRs
            .AddNew
            NullValueChange mRs
            !EmpID = lblEmpid.Caption
            !Branch = CmbBranch.text
            !Location = lblLocation.Caption
            !BonusPeriod = mAc
            !AprDays = Val(txtAprDays.text)
            !MaYDays = Val(TxtMayDays.text)
            !JuneDays = Val(TxtJunDays.text)
            !JulyDays = Val(txtJulyDays.text)
            !AugDays = Val(TxtAugDays.text)
            !SeptDays = Val(TxtSepDays.text)
            !OctDays = Val(TxtOctDays.text)
            !NovDays = Val(txtNovDays.text)
            !DecDays = Val(txtDecDays.text)
            !JanDays = Val(TxtJanDays.text)
            !FebDays = Val(TxtFebDays.text)
            !MarDays = Val(txtMarDays.text)
            
            !AprBasic = Val(TxtAprBasic.text)
            !MaYBasic = Val(txtMayBasic.text)
            !JuneBasic = Val(TxtJuneBasic.text)
            !JulyBasic = Val(TxtJulyBasic.text)
            !AugBasic = Val(TxtAugBasic.text)
            !SeptBasic = Val(TxtSepBasic.text)
            !OctBasic = Val(txtOctBasic.text)
            !NovBasic = Val(TxtNovBasic.text)
            !DecBasic = Val(TxtDecbasic.text)
            !JanBasic = Val(TxtJanBasic.text)
            !FebBasic = Val(TxtFebBasic.text)
            !MarBasic = Val(TxtMarBasic.text)
            
            !TotBasic = Val(LblTot.Caption)
            !BonusCal = Val(LblCalBonus.Caption)
            !BOnusActual = Val(LblActualBonus.Caption)
            !Location = lblLocation.Caption
             
            .Update
            .Close
        End With
    
    MsgBox "Record saved", vbOKOnly + vbInformation
End Sub

Private Sub Form_Load()
    Me.Top = 0
    Me.Width = 13065
    Me.Height = 10080 'Me.Height = Screen.Height - 500
    Dim mRs As New ADODB.Recordset
  '  FromDate = Format(Now, "DD/MM/YYYY")
  '  ToDate = Format(Now, "DD/MM/YYYY")
    
    
    
    mRs.Open "Select Code,Name From " + mnTfatSet + ".dbo.TfatComp", cnndatabase, adOpenDynamic, adLockReadOnly
    CmbComp.Clear
    Do While mRs.EOF <> True
        CmbComp.AddItem mRs!Code + "-" + mRs!Name
        mRs.MoveNext
    Loop
    mRs.Close
    CmbComp.text = CmbComp.List(0)
    If FindValue("Select Isnull(Name,'') From Sysobjects where name ='BonusEntry'") = "" Then
        Dim mStr As String
        mStr = "Create Table BonusEntry (Branch Varchar(10),BonusPeriod varchar(100),Empid varchar(15),AprDays Money,MayDays Money,JuneDays Money,JulyDays Money," _
            & " AugDays Money,SeptDays Money,OctDays Money,NovDays Money,DecDays Money,JanDays Money,FebDays Money,MarDays Money," _
            & " AprBasic Money,MayBasic Money,JuneBasic Money,JulyBasic Money, " _
            & " AugBasic Money,SeptBasic Money,OctBasic Money,NovBasic Money,DecBasic Money,JanBasic Money,FebBasic Money,MarBasic Money, " _
            & " TotBasic Money,Bonuscal Money,BonusActual Money,Location varchar(100))"
        cnndatabase.Execute mStr
    End If
End Sub
Private Function PrintVoucher(xsrl As String, xdesignname As String)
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
            msqlstr = " From BonusEntry Where Empid  In  ('" + xsrl + "') And BonusPeriod = '" + CmbPerd.text + "'"
            Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        
        'Col.Header Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + mnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", cnndatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            msqlstr = "  From BonusEntry Where Empid  In  ('" + xsrl + "') And BonusPeriod = '" + CmbPerd.text + "'"
            Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        
        lastpage = True
        'Footer Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + mnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", cnndatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            msqlstr = "  From BonusEntry Where Empid  In  ('" + xsrl + "') And BonusPeriod = '" + CmbPerd.text + "'"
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
    mHeight = frmmain.StatusBar1.Top
    mWidth = frmmain.Width
    mForm.Top = ((mHeight - mForm.Height) / 2)
    mForm.Left = ((mWidth - mForm.Width) / 2)
End Function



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

Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function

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

