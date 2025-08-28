VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmReceipt 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   ClientHeight    =   8190
   ClientLeft      =   120
   ClientTop       =   120
   ClientWidth     =   8085
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8190
   ScaleWidth      =   8085
   Visible         =   0   'False
   Begin VB.CommandButton CmdPF 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "View Saved Records"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   6360
      Style           =   1  'Graphical
      TabIndex        =   43
      Top             =   1320
      Width           =   1695
   End
   Begin VB.ComboBox CmbParty 
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      ItemData        =   "FrmReceipt.frx":0000
      Left            =   1800
      List            =   "FrmReceipt.frx":000A
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   41
      Top             =   6360
      Width           =   6255
   End
   Begin VB.ComboBox CmbBank 
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      ItemData        =   "FrmReceipt.frx":0017
      Left            =   1800
      List            =   "FrmReceipt.frx":0021
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   38
      Top             =   5760
      Width           =   6255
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
      Left            =   1800
      TabIndex        =   4
      Top             =   4080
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
      Height          =   735
      Left            =   0
      TabIndex        =   29
      Top             =   2040
      Width           =   8055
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
         Left            =   1680
         TabIndex        =   3
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton OptOth 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Other"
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
         Left            =   3360
         TabIndex        =   30
         Top             =   240
         Width           =   1455
      End
      Begin XButtons.XButton cmdRefresh 
         Height          =   465
         Left            =   6720
         TabIndex        =   36
         ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
         Top             =   200
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Refresh"
         Picture         =   "FrmReceipt.frx":002E
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Reference Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   787932
      End
      Begin VB.Label LblSrl 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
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
         Left            =   5160
         TabIndex        =   42
         Top             =   240
         Width           =   1455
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
      Left            =   1800
      TabIndex        =   5
      Top             =   4560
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
      Left            =   1800
      TabIndex        =   6
      Top             =   5160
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
      Left            =   1800
      MultiLine       =   -1  'True
      TabIndex        =   7
      Top             =   6840
      Width           =   6135
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      ScaleHeight     =   465
      ScaleWidth      =   11985
      TabIndex        =   16
      Top             =   7680
      Width           =   12015
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   6795
         TabIndex        =   17
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmReceipt.frx":03A5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   264096
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   5760
         TabIndex        =   8
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmReceipt.frx":0B63
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   264096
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
      ItemData        =   "FrmReceipt.frx":10B5
      Left            =   5145
      List            =   "FrmReceipt.frx":1125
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
      ItemData        =   "FrmReceipt.frx":1201
      Left            =   1695
      List            =   "FrmReceipt.frx":1229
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
      ItemData        =   "FrmReceipt.frx":1269
      Left            =   5160
      List            =   "FrmReceipt.frx":1273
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
      TabIndex        =   9
      Top             =   0
      Width           =   8895
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   7560
         TabIndex        =   10
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmReceipt.frx":1280
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   132984
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Receipt Entry"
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
         TabIndex        =   11
         Top             =   105
         Width           =   4215
      End
   End
   Begin VB.Frame FrameSal 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   0
      TabIndex        =   22
      Top             =   2760
      Visible         =   0   'False
      Width           =   8055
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
         TabIndex        =   28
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
         TabIndex        =   27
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
         TabIndex        =   26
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
         TabIndex        =   25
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
         TabIndex        =   24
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
         TabIndex        =   23
         Top             =   720
         Width           =   1935
      End
   End
   Begin MSComCtl2.DTPicker txtDate 
      Height          =   375
      Left            =   1680
      TabIndex        =   33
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
      Format          =   176685057
      CurrentDate     =   43622
   End
   Begin MSComCtl2.DTPicker txtChqdate 
      Height          =   375
      Left            =   5520
      TabIndex        =   34
      Top             =   4080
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
      Format          =   176685057
      CurrentDate     =   43622
   End
   Begin MSComCtl2.DTPicker txtBillDate 
      Height          =   375
      Left            =   5520
      TabIndex        =   35
      Top             =   4560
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
      Format          =   176685057
      CurrentDate     =   43622
   End
   Begin VB.Label Label13 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Balance"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   375
      Left            =   4080
      TabIndex        =   45
      Top             =   5160
      Width           =   1215
   End
   Begin VB.Label LblBalance 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   375
      Left            =   5640
      TabIndex        =   44
      Top             =   5160
      Width           =   2175
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Received From"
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
      Index           =   5
      Left            =   120
      TabIndex        =   40
      Top             =   6360
      Width           =   1575
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Bank Account"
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
      Index           =   4
      Left            =   0
      TabIndex        =   39
      Top             =   0
      Width           =   1455
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Bank Account"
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
      TabIndex        =   37
      Top             =   5760
      Width           =   1455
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
      Left            =   4080
      TabIndex        =   32
      Top             =   4080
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
      TabIndex        =   31
      Top             =   4080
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
      TabIndex        =   21
      Top             =   4560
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
      Left            =   4080
      TabIndex        =   20
      Top             =   4560
      Width           =   1095
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Receipt Amt"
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
      TabIndex        =   19
      Top             =   5160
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
      TabIndex        =   18
      Top             =   6840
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
      TabIndex        =   15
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
      TabIndex        =   14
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
      TabIndex        =   13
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
      TabIndex        =   12
      Top             =   840
      Width           =   855
   End
End
Attribute VB_Name = "FrmReceipt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 
Public mPrefix As String
Private Sub txtNos_Change()

End Sub

Private Sub CmbBank_Click()
    'MsgBox "" + Mid(CmbBank.Text, InStr(1, CmbBank.Text, "^") + 2, Len(CmbBank.Text)) + "", vbOKOnly
    Dim mLCode As String, mDate As String
    mDate = Format(txtDate.Value, "DD-MMM-YYYY")
    mLCode = Mid(CmbBank.Text, InStr(1, CmbBank.Text, "^") + 2, Len(CmbBank.Text))
    LblBalance.Caption = GetAcBalance(mLCode, mDate)
End Sub


Private Sub CmbParty_Click()
 '   MsgBox "" + CmbParty.Tag + ""
End Sub

Private Sub cmdCancel_Click()
    Form_Load
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub CmdPF_Click()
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
    If OptOth.Value = False And OptNet.Value = False Then
        MsgBox "Option not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If OptNet.Value = True Then
        FrameSal.Visible = True
    Else
        FrameSal.Visible = False
    End If
    Dim mType As String
                
        If OptNet.Value = True Then
            mType = "Net"
        ElseIf OptOth.Value = True Then
            mType = "OTH"
        End If
 Dim rsmain As New ADODB.Recordset
    CmbBank.Clear
    rsmain.CursorLocation = adUseClient
    rsmain.Open "Select * from Master Where contractor='" + CmbContractor.Text + "' and BaseGr='B'", AccessDatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        Do While rsmain.EOF <> True
            CmbBank.AddItem rsmain!Name + " ^ " + CStr(rsmain!ID)
            rsmain.MoveNext
        Loop
    End If
    rsmain.Close
               
        mPrefix = GetPrefixTfat(Format(txtDate.Value, "DD-MMM-YYYY"))
    
      With FrmFind
        .Tag = "LedgerRec"
        .mType = mType
        .Show vbModal
        If .Tag <> "" Then
            LblSrl.Caption = .Tag
            Dim mRsnew As New ADODB.Recordset
            mRsnew.Open "Select * From ContractorLedger Where Subtype='RC' and Type='" + mType + "' and Contractor = '" + CmbContractor.Text + "' and Docdate ='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Prefix='" + mPrefix + "' and Srl ='" + LblSrl.Caption + "' and Credit <>0", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
            If mRsnew.EOF <> True Then
                txtChqno.Text = mRsnew!Cheque
                txtChqdate.Value = Format(mRsnew!chequedate, "DD-MMM-YYYY")
                txtBillno.Text = mRsnew!BIllno
                txtBillDate.Value = Format(mRsnew!Billdate, "DD-MMM-YYYY")
                txtPayment.Text = mRsnew!Credit
                TxtRemark.Text = mRsnew!Remarks
                ComboDataSelect CmbBank, FindValueAccess("Select Name + ' ^ '+ format(ID,'0') from Master Where Id=" + mRsnew!AltCode + "")
                ComboDataSelect CmbParty, FindValueAccess("Select Name+ ' ^ '+ format(ID,'0') from Master Where Id=" + mRsnew!Code + "")
            End If
           mRsnew.Close
        Else
            LblSrl.Caption = ""
        End If
    End With
    Unload FrmFind
   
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
    Dim rsmain As New ADODB.Recordset
    CmbBank.Clear
    rsmain.CursorLocation = adUseClient
    rsmain.Open "Select * from Master Where contractor='" + CmbContractor.Text + "' and BaseGr='B'", AccessDatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        Do While rsmain.EOF <> True
            CmbBank.AddItem rsmain!Name + " ^ " + CStr(rsmain!ID)
            rsmain.MoveNext
        Loop
    End If
    rsmain.Close
        

    If OptOth.Value = False And OptNet.Value = False Then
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
            .Open "Select isnull(Sum(isnull(Credit,0)),0) as PaidAmt From ContractorLedger Where Contractor = '" + CmbContractor.Text + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' And Type='Net' and Subtype='RC'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .EOF = False Then
                If Val(LblNet.Caption) <> 0 Then
                    lblPending.Caption = Val(LblNet.Caption) - Val(rsFind!Paidamt)
                    lblPaid.Caption = Val(LblNet.Caption) - Val(lblPending.Caption)
                Else
                    lblPending.Caption = 0
                    lblPaid.Caption = 0
                End If
            Else
                lblPending.Caption = LblNet.Caption
            End If
            .Close
        End With
    End If
        Dim mType As String
                
        If OptNet.Value = True Then
            mType = "Net"
        ElseIf OptOth.Value = True Then
            mType = "OTH"
        End If
        mPrefix = GetPrefixTfat(Format(txtDate.Value, "DD-MMM-YYYY"))
        
    LblSrl.Caption = GetSnoIncrease("", 6, "ContractorLedger", "Srl", "Branch='HO0000' and SubType='RC' and Prefix='" + mPrefix + "'")
    txtPayment.Text = ""
    txtPayment.Text = 0
    TxtRemark.Text = ""
    txtBillno.Text = ""
    txtBillDate.Value = Now
    txtChqdate.Value = Now
    txtChqno.Text = ""
        
    'FindValue ("Select isnull(max(Srl),0) From ContractorLedger Where Branch='HO0000' and Subtype='RC' and Prefix = '" + mPrefix + "'")
        
'    With rsFind
'        .CursorLocation = adUseClient
'        .Open "Select * From ContractorLedger Where Credit<>0 and Contractor = '" + CmbContractor.Text + "' and Docdate ='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' And Type='" + mType + "' and Subtype='RC'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
'        If .EOF = False Then
'            txtPayment.Text = !Credit
'            TxtRemark.Text = !Remarks
'            txtBillno.Text = !Billno
'            txtBillDate.Value = Format(!Billdate, "DD/MM/YYYY")
'            txtChqno.Text = !Cheque
'            txtChqdate.Value = Format(!Chqdate, "DD/MM/YYYY")
'
'        Else
'            txtPayment.Text = 0
'            TxtRemark.Text = ""
'            txtBillno.Text = ""
'            txtBillDate.Value = Now
'            txtChqdate.Value = Now
'            txtChqno.Text = ""
'        End If
'        .Close
'    End With
    
End Sub

Private Sub cmdSave_Click()
    'ContractorPay
    'Contractor varchar(100),Mon varchar(10),Year varchar(10),Docdate datetime,NetPay Money,PaidAmt Money,Pending Money,Remarks Text
    Dim mType As String
            If LblSrl.Caption = "" Then
             MsgBox "Srl not found , make proper entry", vbOKOnly + vbInformation
             Exit Sub
            End If
         
        If OptNet.Value = True Then
            mType = "Net"
        ElseIf OptOth.Value = True Then
            mType = "OTH"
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
    
    
    
    
    Xmain.gsDbDbf.BeginTrans
        Dim rsAtten As New ADODB.Recordset
        Xmain.gsDbDbf.Execute "Delete From ContractorLedger Where Subtype='RC' and Type='" + mType + "' and Contractor = '" + CmbContractor.Text + "' and Docdate ='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Prefix='" + mPrefix + "' and Srl ='" + LblSrl.Caption + "'"
        If FindValue("Select isnull(Billno,'') From ContractorLedger Where Contractor = '" + CmbContractor.Text + "' and Year='" + dbcYr.Text + "' and Billno='" + txtBillno.Text + "' and Type='" + mType + "' and Subtype='RC' and Prefix = '" + mPrefix + "'") <> "" Then
            MsgBox "Duplicate Billno found ,Can't Continue", vbInformation + vbCritical
            Exit Sub
        End If
        OpenRsAdd rsAtten, "ContractorLedger", ""
        With rsAtten
            For i = 0 To 1
            .AddNew
                !Remarks = TxtRemark.Text
                !Mon = dbcMonth.Text
                !Year = dbcYr.Text
                !Docdate = Format(txtDate.Value, "DD-MMM-YYYY")
                !Billdate = Format(txtBillDate.Value, "DD-MMM-YYYY")
                !Contractor = CmbContractor.Text
                !BIllno = txtBillno.Text
                !Type = mType
                !Cheque = txtChqno.Text
                !chequedate = Format(txtChqdate.Value, "DD-MMM-YYYY")
                If i = 0 Then
                   !Credit = 0
                   !Debit = Val(txtPayment.Text)
                   !AltCode = Mid(CmbBank.Text, InStr(1, CmbBank.Text, "^") + 2, Len(CmbBank.Text))
                   !Code = Mid(CmbParty.Text, InStr(1, CmbParty.Text, "^") + 2, Len(CmbParty.Text))
                   !Sno = "00001"
                Else
                   !Debit = 0
                   !Credit = Val(txtPayment.Text)
                   !Code = Mid(CmbBank.Text, InStr(1, CmbBank.Text, "^") + 2, Len(CmbBank.Text))
                   !AltCode = Mid(CmbParty.Text, InStr(1, CmbParty.Text, "^") + 2, Len(CmbParty.Text))
                   !Sno = "00002"
                End If
                !SubType = "RC"
                !Pending = 0
                !ClearDate = "01/01/1900"
                !Prefix = mPrefix
                !Srl = LblSrl.Caption
                !Branch = "HO0000"
            .Update
            Next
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
    LblSrl.Caption = ""
End Sub

Private Sub Form_Load()
 On Error Resume Next
 Me.Top = 500
 Me.Height = 8320
 Me.Width = 8325
 dbcYr.Text = ""
    Set AccessDatabase = Nothing
    AccessDatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    
    CmbBank.Clear
    CmbParty.Clear
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "Select * from Master Where BaseGr='B'", AccessDatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        Do While rsmain.EOF <> True
            CmbBank.AddItem rsmain!Name + " ^ " + CStr(rsmain!ID)
            rsmain.MoveNext
        Loop
    End If
    rsmain.Close
    
    rsmain.CursorLocation = adUseClient
    rsmain.Open "Select * from Master Where BaseGr='S'", AccessDatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        Do While rsmain.EOF <> True
            CmbParty.AddItem rsmain!Name + " ^ " + CStr(rsmain!ID)
            
            rsmain.MoveNext
        Loop
    End If
    rsmain.Close
    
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
    
    
'    With rsFind
'        .CursorLocation = adUseClient
'        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F007' order by DFT", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
'        CmbPlant.Clear
'        If .EOF = False Then
'            .MoveFirst
'            Do While .EOF = False
'                CmbPlant.AddItem .Fields(0)
'                .MoveNext
'            Loop
'        End If
'        .Close
'    End With
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorLedger' ") = "" Then
              Xmain.gsDbDbf.Execute "Create Table ContractorLedger (Branch varchar(6),Prefix varchar(8),Srl varchar(10),Contractor varchar(100),Mon varchar(10),Year varchar(10),Docdate datetime,Pending Money,Remarks Text,Credit Money,Debit Money,Code varchar(9),Sno varchar(5),AltCode varchar(9),BillNo varchar(100),BillDate DateTime,Cheque varchar(100),ChequeDate Datetime,ClearDate DateTime,Type varchar(3),SubType varchar(2))"
    End If
    TxtRemark.Text = ""
    txtPayment.Text = 0
    LblNet.Caption = 0
    lblPaid.Caption = 0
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


Public Function GetSnoIncrease(mSno As String, mLength As Integer, Optional mtable As String = "", Optional mField As String = "", Optional mCond As String = "", Optional mSkipLengthFill As Boolean = False)
    If mtable = "" Then
        mSno = CStr(Val(mSno) + 1)
    Else
        mSno = CStr(Val(FindData(mtable, "IsNull(Max(Cast(" + mField + " as int)),0)", mCond)) + 1)
    End If
    If Len(mSno) < mLength And mSkipLengthFill = False Then
        mSno = Replace(Space(mLength - Len(mSno)), " ", "0") + mSno
    End If
    GetSnoIncrease = mSno
End Function

Public Function FindData(mtable As String, mField As String, Optional mCond As String = "", Optional mdatatype As String = "T", Optional mSqlStr As String = "", Optional mTSGeneral As Boolean = False)
    On Error GoTo mError
    If mdatatype = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mtable = "TSGeneral.Dbo." + mtable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(mSqlStr <> "", mSqlStr, "Select " + mField + " From " + mtable + IIf(mCond <> "", " Where " + mCond, "")), Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

Public Function GetPrefixTfat(mDt As String)
    Dim mDate As String
    mDate = mDt
    GetPrefixTfat = ""
    Dim mYear As String, mP As String
    If mDate <> "" Then
        mYear = Trim(CStr(Year(mDate)))
        If Month(mDate) >= 1 And Month(mDate) <= 3 Then
            mP = Right(Trim(CStr(Val(mYear) - 1)), 2)
            mP = mP + "04" + Right(mYear, 2) + "03"
        Else
            mP = Right(Trim(CStr(Val(mYear))), 2)
            mP = mP + "04" + Right(mYear + 1, 2) + "03"
        End If
        GetPrefixTfat = mP
    End If
End Function
Public Function FindValueAccess(mstr As String) As String
    FindValueAccess = ""
    Dim rsData As New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.Open mstr, AccessDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        FindValueAccess = rsData.Fields(0).Value
    End If
    rsData.Close
End Function
Public Function ComboDataSelect(mCmb As ComboBox, mstr As String)
    Dim i As Integer
    For i = 0 To mCmb.ListCount - 1
        mCmb.ListIndex = i
        If mCmb.Text = mstr Then Exit For
    Next
End Function

