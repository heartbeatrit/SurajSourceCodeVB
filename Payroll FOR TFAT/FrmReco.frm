VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmReco 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   ClientHeight    =   7845
   ClientLeft      =   120
   ClientTop       =   120
   ClientWidth     =   8085
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   7845
   ScaleWidth      =   8085
   Visible         =   0   'False
   Begin VB.ComboBox CmbPlant 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1680
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   44
      Top             =   6000
      Width           =   2895
   End
   Begin VB.TextBox txtChqno 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFEEEE&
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
      Left            =   1680
      TabIndex        =   5
      Top             =   4440
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Options"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1095
      Left            =   0
      TabIndex        =   30
      Top             =   1800
      Width           =   8055
      Begin VB.OptionButton OptDress 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Dress  Pay"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   6240
         TabIndex        =   37
         Top             =   600
         Width           =   1335
      End
      Begin VB.OptionButton OptGST 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "G.S.T Pay"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   4320
         TabIndex        =   36
         Top             =   600
         Width           =   1335
      End
      Begin VB.OptionButton OptComm 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Commission"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   2640
         TabIndex        =   35
         Top             =   600
         Width           =   1335
      End
      Begin VB.OptionButton OptPTax 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "P. Tax"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   6240
         TabIndex        =   34
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton OptNet 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Net Payable"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   960
         TabIndex        =   3
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton OptMedical 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Medical Exp."
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   2640
         TabIndex        =   33
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton OptOT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "O.T."
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   4320
         TabIndex        =   32
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton OptPF 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "PF"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   960
         TabIndex        =   31
         Top             =   600
         Width           =   735
      End
   End
   Begin VB.TextBox txtBillno 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFEEEE&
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
      Left            =   1680
      TabIndex        =   6
      Top             =   4920
      Width           =   1815
   End
   Begin VB.TextBox txtPayment 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFEEEE&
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
      Left            =   1680
      TabIndex        =   7
      Top             =   5400
      Width           =   1815
   End
   Begin VB.TextBox TxtRemark 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFEEEE&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   1680
      MultiLine       =   -1  'True
      TabIndex        =   8
      Top             =   6480
      Width           =   6255
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      ScaleHeight     =   465
      ScaleWidth      =   11985
      TabIndex        =   17
      Top             =   7320
      Width           =   12015
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   6795
         TabIndex        =   18
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmReco.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   330094
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   5760
         TabIndex        =   9
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmReco.frx":07BE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   330094
      End
   End
   Begin VB.ComboBox dbcYr 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "FrmReco.frx":0D10
      Left            =   5145
      List            =   "FrmReco.frx":0D80
      TabIndex        =   2
      Text            =   "Combo1"
      Top             =   1320
      Width           =   1095
   End
   Begin VB.ComboBox dbcMonth 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "FrmReco.frx":0E5C
      Left            =   1695
      List            =   "FrmReco.frx":0E84
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1320
      Width           =   795
   End
   Begin VB.ComboBox CmbContractor 
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "FrmReco.frx":0EC4
      Left            =   5160
      List            =   "FrmReco.frx":0ECE
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   840
      Width           =   2895
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   8865
      TabIndex        =   10
      Top             =   0
      Width           =   8895
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   7560
         TabIndex        =   11
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmReco.frx":0EDB
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   330112
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Contractor Payment Entry"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   105
         Width           =   4215
      End
   End
   Begin XButtons.XButton cmdRefresh 
      Height          =   465
      Left            =   120
      TabIndex        =   4
      ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
      Top             =   3120
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Refresh"
      Picture         =   "FrmReco.frx":1699
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Reference Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   461192
   End
   Begin VB.Frame FrameSal 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   1440
      TabIndex        =   23
      Top             =   3000
      Visible         =   0   'False
      Width           =   6615
      Begin VB.Label lblPaid 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "Cambria"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   4560
         TabIndex        =   29
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label LblNet 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "Cambria"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   1320
         TabIndex        =   28
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Paid"
         BeginProperty Font 
            Name            =   "MS Reference Sans Serif"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3360
         TabIndex        =   27
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Net Total"
         BeginProperty Font 
            Name            =   "MS Reference Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Pending"
         BeginProperty Font 
            Name            =   "MS Reference Sans Serif"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3360
         TabIndex        =   25
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label lblPending 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "Cambria"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   4560
         TabIndex        =   24
         Top             =   720
         Width           =   1935
      End
   End
   Begin MSComCtl2.DTPicker txtDate 
      Height          =   375
      Left            =   1680
      TabIndex        =   40
      Top             =   840
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   197722113
      CurrentDate     =   43622
   End
   Begin MSComCtl2.DTPicker txtChqdate 
      Height          =   375
      Left            =   5160
      TabIndex        =   41
      Top             =   4440
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   197722113
      CurrentDate     =   43622
   End
   Begin MSComCtl2.DTPicker txtBillDate 
      Height          =   375
      Left            =   5160
      TabIndex        =   42
      Top             =   4920
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   197722113
      CurrentDate     =   43622
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Plant"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   43
      Top             =   6000
      Width           =   1215
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   3720
      TabIndex        =   39
      Top             =   4440
      Width           =   1095
   End
   Begin VB.Label Label11 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cheque No."
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   120
      TabIndex        =   38
      Top             =   4440
      Width           =   1335
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Bill No"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   120
      TabIndex        =   22
      Top             =   4920
      Width           =   1095
   End
   Begin VB.Label Label9 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Bill Date"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   3720
      TabIndex        =   21
      Top             =   4920
      Width           =   1095
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Payment "
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   20
      Top             =   5400
      Width           =   1455
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Remarks"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   19
      Top             =   6480
      Width           =   1215
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Salary Year"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   3720
      TabIndex        =   16
      Top             =   1320
      Width           =   1455
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Salary Month"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   120
      TabIndex        =   15
      Top             =   1320
      Width           =   1455
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Contractor"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   3720
      TabIndex        =   14
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   120
      TabIndex        =   13
      Top             =   840
      Width           =   855
   End
End
Attribute VB_Name = "FrmReco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub txtNos_Change()

End Sub

Private Sub cmdCancel_Click()
    Form_Load
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdRefresh_Click()
    Dim rsFind As New ADODB.Recordset, mDate As String
    If CmbContractor.Text = "" Then
        MsgBox "Contractor Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
   End If
   If dbcMonth.Text = "" Then
        MsgBox "Month Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
   End If
   If dbcYr.Text = "" Then
        MsgBox "Year Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
   End If
    mDate = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text) & "/" & dbcMonth.ListIndex + 1 & "/" & dbcYr.Text
    

    If OptOT.Value = False And OptComm.Value = False And OptDress.Value = False And OptGST.Value = False And OptNet.Value = False And OptMedical.Value = False And OptPF.Value = False And OptPTax.Value = False Then
        MsgBox "Option not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If OptNet.Value = True Then
        FrameSal.Visible = True
    Else
        FrameSal.Visible = False
    End If
    
    If OptNet.Value = True Then
        With rsFind
            .CursorLocation = adUseClient
            .Open "Select Sum(isnull(NetSalary,0)) as NetPay From Monthly Inner Join Addon@E ON Monthly.Empid = Addon@E.Code Where Monthly.Mondate ='" + Format(mDate, "DD-MMM-YYYY") + "' And F005='" + CmbContractor.Text + "' ", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .EOF = False Then
                LblNet.Caption = IIf(IsNull(rsFind!NetPay) = True, 0, rsFind!NetPay)
            Else
                LblNet.Caption = 0
            End If
            .Close
        End With
        
        With rsFind
            .CursorLocation = adUseClient
            .Open "Select isnull(Sum(isnull(PaidAmt,0)),0) as PaidAmt From ContractorPay Where Contractor = '" + CmbContractor.Text + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' And Type='Net Pay' and plant='" + CmbPlant.Text + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .EOF = False Then
                If Val(LblNet.Caption) <> 0 Then
                    lblPending.Caption = Val(LblNet.Caption) - Val(rsFind!Paidamt)
                    LBLPAID.Caption = Val(LblNet.Caption) - Val(lblPending.Caption)
                Else
                    lblPending.Caption = 0
                    LBLPAID.Caption = 0
                End If
            Else
                lblPending.Caption = LblNet.Caption
            End If
            .Close
        End With
        End If
        Dim mType As String
                
        If OptNet.Value = True Then
            mType = "Net Pay"
        ElseIf OptOT.Value = True Then
            mType = "OT"
        ElseIf OptPF.Value = True Then
            mType = "PF"
        ElseIf OptPTax.Value = True Then
            mType = "PTax"
        ElseIf OptComm.Value = True Then
            mType = "Commission"
        ElseIf OptDress.Value = True Then
            mType = "Dress"
        ElseIf OptGST.Value = True Then
            mType = "GST"
        ElseIf OptMedical.Value = True Then
            mType = "Medical"
        End If
        
        
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select * From ContractorPay Where PLant='" + CmbPlant.Text + "' and  Contractor = '" + CmbContractor.Text + "' and Docdate ='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' And Type='" + mType + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            txtPayment.Text = !Paidamt
            TxtRemark.Text = !Remarks
            txtBillno.Text = !BIllno
            txtBillDate.Value = Format(!Billdate, "DD/MM/YYYY")
            txtChqno.Text = !Chqno
            txtChqdate.Value = Format(!Chqdate, "DD/MM/YYYY")
        Else
            txtPayment.Text = 0
            TxtRemark.Text = ""
            txtBillno.Text = ""
            txtBillDate.Value = Now
            txtChqdate.Value = Now
            txtChqno.Text = ""
        End If
        .Close
    End With
End Sub

Private Sub cmdSave_Click()
    'ContractorPay
    'Contractor varchar(100),Mon varchar(10),Year varchar(10),Docdate datetime,NetPay Money,PaidAmt Money,Pending Money,Remarks Text
    Dim mType As String
                
        If OptNet.Value = True Then
            mType = "Net Pay"
        ElseIf OptOT.Value = True Then
            mType = "OT"
        ElseIf OptPF.Value = True Then
            mType = "PF"
        ElseIf OptPTax.Value = True Then
            mType = "PTax"
        ElseIf OptComm.Value = True Then
            mType = "Commission"
        ElseIf OptDress.Value = True Then
            mType = "Dress"
        ElseIf OptGST.Value = True Then
            mType = "GST"
        ElseIf OptMedical.Value = True Then
            mType = "Medical"
        Else
            mType = ""
        End If
    If mType = "" Then
        MsgBox "Option not selected, can't pay ", vbInformation + vbCritical
        Exit Sub
    End If
    
    If OptNet.Value = True Then
    If Val(lblPending.Caption) = 0 Then
        MsgBox "Pending Amount not found , can't pay ", vbInformation + vbCritical
        Exit Sub
    End If
    If Val(LblNet.Caption) = 0 Then
        MsgBox "Net Amount not found , can't pay ", vbInformation + vbCritical
        Exit Sub
    End If
    If Val(txtPayment.Text) > Val(lblPending.Caption) Then
        MsgBox "Can't pay more than pending", vbInformation + vbCritical
        Exit Sub
    End If
    End If
    
    If Val(txtPayment.Text) <> 0 Then
    Else
        MsgBox "Amount not entered", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    
    If FindValue("Select isnull(Billno,'') From ContractorPay Where Contractor = '" + CmbContractor.Text + "' and year='" + dbcYr.Text + "' and Billno='" + txtBillno.Text + "' and Type='" + mType + "'") <> "" Then
        MsgBox "Duplicate Billno found ,Can't Continue", vbInformation + vbCritical
        Exit Sub
    End If
    Xmain.gsDbDbf.BeginTrans
    Dim rsAtten As New ADODB.Recordset
        Xmain.gsDbDbf.Execute "Delete From ContractorPay Where plant='" + CmbPlant.Text + "' and Type='" + mType + "' and Contractor = '" + CmbContractor.Text + "' and Docdate ='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' "
        OpenRsAdd rsAtten, "ContractorPay", ""
        With rsAtten
            .AddNew
            'NullValueCheck rsAtten
            !Remarks = TxtRemark.Text
            !Mon = dbcMonth.Text
            !Year = dbcYr.Text
            !Docdate = Format(txtDate.Value, "DD-MMM-YYYY")
            !Billdate = Format(txtBillDate.Value, "DD-MMM-YYYY")
            !Contractor = CmbContractor.Text
            !NetPay = Val(LblNet.Caption)
            !Paidamt = Val(txtPayment.Text)
            !Remarks = TxtRemark.Text
            !BIllno = txtBillno.Text
            !Type = mType
            !Plant = CmbPlant.Text
            !Chqno = txtChqno.Text
            !Chqdate = Format(txtChqdate.Value, "DD-MMM-YYYY")
            If OptNet.Value = True Then
                Dim mPaidAMt As String
                mPaidAMt = FindValue("SElect isnull(Sum(PaidAmt),0) From ContractorPay Where Contractor = '" + CmbContractor.Text + "'  and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "'")
                If Val(mPaidAMt) = 0 Then
                    !Pending = Val(LblNet.Caption) - Val(txtPayment.Text)
                Else
                    !Pending = Val(LblNet.Caption) - (Val(mPaidAMt) + Val(txtPayment.Text))
                End If
            Else
               !Pending = 0
            End If
            .Update
            .Close
        End With
        
    Xmain.gsDbDbf.CommitTrans
    MsgBox "Record Saved", vbOKOnly
    
    'Form_Load
    txtBillDate.Value = Now
    txtChqdate.Value = Now
    txtPayment.Text = ""
    TxtRemark.Text = ""
    txtChqno.Text = ""
    txtBillno.Text = ""
    
End Sub

Private Sub Form_Load()
 On Error Resume Next
 Me.Top = 500
 Me.Height = 8085
 Me.Width = 8325
 dbcYr.Text = ""
 Dim rsFind As New ADODB.Recordset
    FrameSal.Visible = False
    txtChqno.Text = ""
    txtBillno.Text = ""
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F005' order by DFT", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        CmbContractor.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbContractor.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F007' order by DFT", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        CmbPlant.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbPlant.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorPay' ") = "" Then
              Xmain.gsDbDbf.Execute "Create Table ContractorPay (Contractor varchar(100),Mon varchar(10),Year varchar(10),Docdate datetime,NetPay Money,PaidAmt Money,Pending Money,Remarks Text)"
    End If
        TxtRemark.Text = ""
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorPay' And Column_name='Billno'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table ContractorPay Add Billno varchar(100)"
              Xmain.gsDbDbf.Execute "Update ContractorPay Set Billno =''"
    End If
    
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorPay' And Column_name='Billdate'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table ContractorPay Add BillDate datetime"
              Xmain.gsDbDbf.Execute "Update ContractorPay Set Billdate=''"
    End If
    
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorPay' And Column_name='ChqNo'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table ContractorPay Add Chqno varchar(100)"
              Xmain.gsDbDbf.Execute "Update ContractorPay Set ChQno =''"
    End If
    
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorPay' And Column_name='ChqDate'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table ContractorPay Add ChqDate datetime"
              Xmain.gsDbDbf.Execute "Update ContractorPay Set ChqDate=''"
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorPay' And Column_name='Type'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table ContractorPay Add Type varchar(100)"
              Xmain.gsDbDbf.Execute "Update ContractorPay Set Type =''"
    End If
    
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorPay' And Column_name='Plant'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table ContractorPay Add Plant varchar(100)"
              Xmain.gsDbDbf.Execute "Update ContractorPay Set Plant =''"
    End If
    
    
    txtPayment.Text = 0
    LblNet.Caption = 0
    LBLPAID.Caption = 0
    lblPending.Caption = 0
    txtDate.Value = Format(Now, "DD/MM/YYYY")
    txtBillDate.Value = Format(Now, "DD/MM/YYYY")
    txtChqdate.Value = Format(Now, "DD/MM/YYYY")
End Sub

Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function
Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), CnndatabaseTarget, adOpenStatic, adLockReadOnly, adCmdText
End Function
Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        'Debug.Print CStr(xdatabase.Fields(i).Type) + "  " + xdatabase.Fields(i).Name
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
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
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


