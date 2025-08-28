VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{143BC727-C2E3-11D3-8405-008048CACFAA}#1.1#0"; "Etched.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmVoucherEntry 
   Appearance      =   0  'Flat
   BackColor       =   &H00DBE0CB&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8940
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9780
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8940
   ScaleWidth      =   9780
   Begin VB.TextBox txtBillNo 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7920
      TabIndex        =   6
      Top             =   2160
      Width           =   1575
   End
   Begin VB.TextBox txtPayable 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   52
      Top             =   8520
      Width           =   1575
   End
   Begin VB.TextBox txtSGSTMain 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7920
      Locked          =   -1  'True
      TabIndex        =   51
      Top             =   7920
      Width           =   1575
   End
   Begin VB.TextBox txtCGSTMain 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7920
      Locked          =   -1  'True
      TabIndex        =   50
      Top             =   7440
      Width           =   1575
   End
   Begin VB.TextBox txtSGST 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   49
      Top             =   7920
      Width           =   1575
   End
   Begin VB.TextBox txtCGST 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   48
      Top             =   7440
      Width           =   1575
   End
   Begin VB.TextBox txtGrandTotal 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   47
      Top             =   6960
      Width           =   1575
   End
   Begin VB.TextBox txtTCSAmt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7920
      Locked          =   -1  'True
      TabIndex        =   46
      Top             =   6480
      Width           =   1575
   End
   Begin VB.TextBox txtTotal4 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   45
      Top             =   6480
      Width           =   1575
   End
   Begin VB.TextBox txtLWF 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      TabIndex        =   11
      Top             =   6000
      Width           =   1575
   End
   Begin VB.TextBox txtTotal3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   44
      Top             =   5520
      Width           =   1575
   End
   Begin VB.TextBox txtAdminC 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Height          =   375
      Left            =   7920
      TabIndex        =   10
      Top             =   5040
      Width           =   1575
   End
   Begin VB.TextBox txtPFEmp 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   43
      Top             =   5040
      Width           =   1575
   End
   Begin VB.TextBox txtTotal2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   42
      Top             =   4560
      Width           =   1575
   End
   Begin VB.TextBox TxtComm 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      TabIndex        =   8
      Top             =   3120
      Width           =   1575
   End
   Begin VB.TextBox txtFood 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H0080FFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   4080
      Width           =   1575
   End
   Begin VB.TextBox TxtTotal1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   41
      Top             =   3600
      Width           =   1575
   End
   Begin VB.TextBox TxtPFAmtComp 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      TabIndex        =   7
      Top             =   2640
      Width           =   1575
   End
   Begin VB.TextBox txtGrossSal 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   40
      Top             =   2160
      Width           =   1575
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00404000&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   11265
      TabIndex        =   13
      Top             =   0
      Width           =   11295
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   9240
         TabIndex        =   14
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmVoucherEntry.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   12060614
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Worker Bill Entry Monthly"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   105
         Width           =   4215
      End
   End
   Begin VB.ComboBox dbcMonth 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmVoucherEntry.frx":07BE
      Left            =   1575
      List            =   "FrmVoucherEntry.frx":07E6
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   840
      Width           =   795
   End
   Begin VB.ComboBox dbcYr 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmVoucherEntry.frx":0826
      Left            =   5025
      List            =   "FrmVoucherEntry.frx":0896
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   840
      Width           =   1095
   End
   Begin VB.ComboBox CmbContractor 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmVoucherEntry.frx":0972
      Left            =   1560
      List            =   "FrmVoucherEntry.frx":0974
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1440
      Width           =   1815
   End
   Begin VB.ComboBox CmbLocation 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmVoucherEntry.frx":0976
      Left            =   5040
      List            =   "FrmVoucherEntry.frx":0978
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1440
      Width           =   1935
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   8655
      TabIndex        =   16
      Top             =   8445
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmVoucherEntry.frx":097A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526854
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   7560
      TabIndex        =   12
      Top             =   8445
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      Caption         =   "&Save"
      Picture         =   "FrmVoucherEntry.frx":1138
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526854
   End
   Begin XButtons.XButton XButton2 
      Height          =   465
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      Caption         =   "&Save"
      Picture         =   "FrmVoucherEntry.frx":168A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526854
   End
   Begin Etched.EtchedLine EtchedLine1 
      Height          =   30
      Index           =   0
      Left            =   0
      TabIndex        =   18
      Top             =   8400
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   53
   End
   Begin Etched.EtchedLine EtchedLine1 
      Height          =   30
      Index           =   1
      Left            =   0
      TabIndex        =   37
      Top             =   2040
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   53
   End
   Begin XButtons.XButton cmdRefresh 
      Height          =   465
      Left            =   8160
      TabIndex        =   5
      ToolTipText     =   "click (of F5) to Refresh Calculations"
      Top             =   1440
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Refresh"
      Picture         =   "FrmVoucherEntry.frx":1BDC
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526854
   End
   Begin MSComCtl2.DTPicker txtDate 
      Height          =   375
      Left            =   7920
      TabIndex        =   2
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
      Format          =   155451393
      CurrentDate     =   43622
   End
   Begin XButtons.XButton XButton1 
      Height          =   465
      Left            =   6480
      TabIndex        =   55
      ToolTipText     =   "Go Ahead"
      Top             =   8445
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmVoucherEntry.frx":1F53
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526854
   End
   Begin VB.Label lblEmpid 
      BackColor       =   &H80000007&
      Height          =   2175
      Left            =   5160
      TabIndex        =   56
      Top             =   2640
      Width           =   4335
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   20
      Left            =   7080
      TabIndex        =   54
      Top             =   840
      Width           =   405
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Gross Salary"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   19
      Left            =   0
      TabIndex        =   53
      Top             =   0
      Width           =   1080
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "SGST"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   18
      Left            =   240
      TabIndex        =   39
      Top             =   7920
      Width           =   465
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CGST"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   17
      Left            =   240
      TabIndex        =   38
      Top             =   7440
      Width           =   480
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Grand Total"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   270
      Index           =   16
      Left            =   240
      TabIndex        =   36
      Top             =   6960
      Width           =   1140
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "@ 1%"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   15
      Left            =   5280
      TabIndex        =   35
      Top             =   6480
      Width           =   435
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL 4"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   270
      Index           =   14
      Left            =   240
      TabIndex        =   34
      Top             =   6480
      Width           =   810
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "L.W.F."
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   13
      Left            =   240
      TabIndex        =   33
      Top             =   6000
      Width           =   615
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL 3"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   270
      Index           =   12
      Left            =   240
      TabIndex        =   32
      Top             =   5520
      Width           =   810
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PF ADMN. CHARGES"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   11
      Left            =   5280
      TabIndex        =   31
      Top             =   5040
      Width           =   1755
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "P.F (  EMPLOYERS SHARE )"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   10
      Left            =   240
      TabIndex        =   30
      Top             =   5040
      Width           =   2355
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL 2"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   270
      Index           =   9
      Left            =   240
      TabIndex        =   29
      Top             =   4560
      Width           =   810
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "LESS FOOD"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   8
      Left            =   240
      TabIndex        =   28
      Top             =   4080
      Width           =   975
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL 1"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   270
      Index           =   7
      Left            =   240
      TabIndex        =   27
      Top             =   3600
      Width           =   810
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "P.F (  EMPLOYERS SHARE )"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   6
      Left            =   240
      TabIndex        =   26
      Top             =   2640
      Width           =   2355
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Commission"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   5
      Left            =   240
      TabIndex        =   25
      Top             =   3120
      Width           =   1065
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Month   "
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   0
      Left            =   255
      TabIndex        =   24
      Top             =   840
      Width           =   720
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Year "
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   31
      Left            =   3720
      TabIndex        =   23
      Top             =   840
      Width           =   450
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Contractor"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   1
      Left            =   240
      TabIndex        =   22
      Top             =   1440
      Width           =   930
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bill No"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   2
      Left            =   5280
      TabIndex        =   21
      Top             =   2160
      Width           =   540
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Location"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   3
      Left            =   3720
      TabIndex        =   20
      Top             =   1440
      Width           =   750
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Gross Salary"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   4
      Left            =   240
      TabIndex        =   19
      Top             =   2160
      Width           =   1080
   End
End
Attribute VB_Name = "FrmVoucherEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub CmbContractor_Click()
   ' txtRate.Text = GetRate(CmbContractor.Text)
   ' TxtRateAbove.Text = GetRateAbove(CmbContractor.Text)
End Sub

Private Sub CmbContractor_LostFocus()
   ' txtRate.Text = GetRate(CmbContractor.Text)
   ' TxtRateAbove.Text = GetRateAbove(CmbContractor.Text)
End Sub

Private Sub cmdCancel_Click()
    Form_Load
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdRefresh_Click()
    dbcMonth.Enabled = False
    dbcYr.Enabled = False
    CmbContractor.Enabled = False
    CmbLocation.Enabled = False
    
    
    Dim mRecordSetNew As New ADODB.Recordset, mrs As New ADODB.Recordset
    Dim mstr As String
    
    
    mstr = "Select * from CVoucher Where Mon = '" + dbcMonth.Text + "' And Yr = '" + dbcYr.Text + "' And Contractor = '" + CmbContractor.Text + "' and EntryDate ='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'"
    If CmbLocation.Text <> "" Then
            mstr = mstr + " And Location = '" + CmbLocation.Text + "'"
    End If
    mRecordSetNew.Open mstr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
    If mRecordSetNew.EOF <> True Then
            txtGrossSal.Text = Round(mRecordSetNew!GrossSal, 0)
            txtAdminC.Text = mRecordSetNew!AdminC
            txtCGST.Text = mRecordSetNew!CGST
            txtCGSTMain.Text = mRecordSetNew!CGSTMain
            txtSGST.Text = mRecordSetNew!SGST
            txtSGSTMain.Text = mRecordSetNew!SGSTMain
            
            TxtComm.Text = mRecordSetNew!Commision
            txtFood.Text = mRecordSetNew!Food
            txtGrandTotal.Text = mRecordSetNew!GrandTotal
            TxtTotal1.Text = mRecordSetNew!Total1
            txtTotal2.Text = mRecordSetNew!Total2
            txtTotal3.Text = mRecordSetNew!Total3
            txtTotal4.Text = mRecordSetNew!Total4
            txtLWF.Text = mRecordSetNew!LWF
            txtPayable.Text = mRecordSetNew!NetPay
            TxtPFAmtComp.Text = mRecordSetNew!PFComp
            txtPFEmp.Text = mRecordSetNew!PFEmp
            txtTCSAmt.Text = mRecordSetNew!TCSAmt
            txtBillNo.Text = mRecordSetNew!BIllno
            txtDate.Value = Format(mRecordSetNew!EntryDate, "DD-MMM-YYYY")
            lblEmpid = mRecordSetNew!Empids
    Else
                Dim mRec As New ADODB.Recordset
                
                Dim mEmpidsnew As String
                mEmpidsnew = ""
                Dim mR As New ADODB.Recordset
                mR.Open "Select empids From CVoucher  Where Mon = '" + dbcMonth.Text + "' And Yr = '" + dbcYr.Text + "' And Contractor = '" + CmbContractor.Text + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                
                Do While mR.EOF <> True
                   ' mEmpidsnew = mEmpidsnew + mR!Empids
                    If mR!Empids <> "" Then
                        If mEmpidsnew = "" Then
                            mEmpidsnew = mR!Empids
                        Else
                            mEmpidsnew = mEmpidsnew + "," + mR!Empids
                        End If
                    End If
                    mR.MoveNext
                Loop
                mR.Close
                
                
                mstr = "Select Sum(GrossSal) as GrossSal,Sum(PFAmt) as PFAmt,Sum(Proftax) as ProfTax,Sum(Basic) as Basic,Sum(OtherAmt) as OtherAmt," _
                    & "  Sum(Otherded) as OtherDed,Sum(Food) as Food,Sum(TotalAllow) as TotalAllow,Sum(TotalDed) as TotalDed,Sum(NetSalary) as NetSalary from SalaryPaidStatus" _
                    & " Where Mon = '" + dbcMonth.Text + "' And Yr = '" + dbcYr.Text + "' And Contractor = '" + CmbContractor.Text + "' and Paid='Yes'"
                    
                    If CmbLocation.Text <> "" Then
                        mstr = mstr + " And Location = '" + CmbLocation.Text + "'"
                    End If
                    If mEmpidsnew <> "" Then
                        mstr = mstr + " and Empid not in (" + mEmpidsnew + ") "
                    End If
                mRec.Open mstr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                If mRec.EOF <> True Then
                        If IsNull(mRec!GrossSal) <> True Then
                            txtGrossSal.Text = Round(mRec!GrossSal, 0)
                            txtAdminC.Text = 0
                            txtCGST.Text = 0
                            txtCGSTMain.Text = 0
                            TxtComm.Text = 0
                            txtFood.Text = Round(mRec!Food, 0)
                            txtGrandTotal.Text = 0
                            TxtTotal1.Text = 0
                            txtTotal2.Text = 0
                            txtTotal3.Text = 0
                            txtTotal4.Text = 0
                            txtLWF.Text = 0
                            txtPayable.Text = 0
                            TxtPFAmtComp.Text = 0
                            txtPFEmp.Text = Round(mRec!PFAMt, 0)
                            txtTCSAmt.Text = 0
                            
                            mstr = "Select Empid from SalaryPaidStatus" _
                            & " Where Mon = '" + dbcMonth.Text + "' And Yr = '" + dbcYr.Text + "' And Contractor = '" + CmbContractor.Text + "' and Paid='Yes'"
                            If CmbLocation.Text <> "" Then
                                mstr = mstr + " And Location = '" + CmbLocation.Text + "'"
                            End If
                            Dim mRecNew As New ADODB.Recordset, mEmpids As String
                            mRecNew.Open mstr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                            If mRecNew.EOF <> True Then
                                Do While mRecNew.EOF <> True
                                    If mEmpids = "" Then
                                        mEmpids = "'" + mRecNew!Empid + "',"
                                    Else
                                        mEmpids = mEmpids + "'" + mRecNew!Empid + "',"
                                    End If
                                    mRecNew.MoveNext
                                    
                                Loop
                            End If
                            mRecNew.Close
                            mEmpids = Left(mEmpids, Len(mEmpids) - 1)
                            lblEmpid.Caption = mEmpids
                        End If
                Else
                        txtGrossSal.Text = ""
                        txtAdminC.Text = ""
                        txtCGST.Text = ""
                        txtCGSTMain.Text = ""
                        TxtComm.Text = ""
                        txtFood.Text = ""
                        txtGrandTotal.Text = ""
                        TxtTotal1.Text = ""
                        txtTotal2.Text = ""
                        txtTotal3.Text = ""
                        txtTotal4.Text = ""
                        txtLWF.Text = ""
                        txtPayable.Text = ""
                        TxtPFAmtComp.Text = ""
                        txtPFEmp.Text = ""
                        txtTCSAmt.Text = ""
                End If
                mRec.Close
    End If
    mRecordSetNew.Close
    CalcTotal
End Sub

Private Sub cmdSave_Click()
    dbcMonth.Enabled = True
    dbcYr.Enabled = True
    CmbContractor.Enabled = True
    CmbLocation.Enabled = True
    
    If dbcMonth.Text = "" Then
        MsgBox "Month not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If dbcYr.Text = "" Then
        MsgBox "Year not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
     If txtBillNo.Text = "" Then
        MsgBox "Bill no not entered ", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbContractor.Text = "" Then
        MsgBox "Contractor not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbLocation.Text = "" Then
        MsgBox "Location not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If Val(txtGrossSal.Text) <= 0 Then
        MsgBox "Can't Save", vbOKOnly + vbInformation
        Exit Sub
    End If
      
      Dim rsAtten As New ADODB.Recordset
      Xmain.gsDbDbf.Execute "Delete From CVoucher where Mon = '" + dbcMonth.Text + "' and Yr= '" + dbcYr.Text + "' and contractor='" + CmbContractor.Text + "' and Location='" + CmbLocation.Text + "' and EntryDate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "'"
      OpenRsAdd rsAtten, "CVoucher"
            With rsAtten
                .AddNew
                NullValueCheck rsAtten
                !BIllno = txtBillNo.Text
                !EntryDate = Format(txtDate.Value, "DD-MMM-YYYY")
                !Mon = dbcMonth.Text
                !Yr = dbcYr.Text
                !Contractor = CmbContractor.Text
                !Location = CmbLocation.Text
                !GrossSal = Val(txtGrossSal.Text)
                !AdminC = Val(txtAdminC.Text)
                !Total1 = Val(TxtTotal1.Text)
                !Total2 = Val(txtTotal2.Text)
                !Total3 = Val(txtTotal3.Text)
                !Total4 = Val(txtTotal4.Text)
                !CGST = Val(txtCGST.Text)
                !CGSTMain = Val(txtCGSTMain.Text)
                !SGST = Val(txtCGST.Text)
                !SGSTMain = Val(txtCGSTMain.Text)
                !Commision = Val(TxtComm.Text)
                !Food = Val(txtFood.Text)
                !GrandTotal = Val(txtGrandTotal.Text)
                 !LWF = Val(txtLWF.Text)
                 !NetPay = Val(txtPayable.Text)
                 !PFComp = Val(TxtPFAmtComp.Text)
                 !PFEmp = Val(txtPFEmp.Text)
                 !TCSAmt = Val(txtTCSAmt.Text)
                 !Empids = lblEmpid.Caption
                .Update
                'Next
            End With
       rsAtten.Close
       'Form_Load
    txtGrossSal.Text = ""
    txtAdminC.Text = ""
    txtCGST.Text = ""
    txtCGSTMain.Text = ""
    txtSGST.Text = ""
    txtSGSTMain.Text = ""
    TxtComm.Text = ""
    txtFood.Text = ""
    txtGrandTotal.Text = ""
    TxtTotal1.Text = ""
    txtTotal2.Text = ""
    txtTotal3.Text = ""
    txtTotal4.Text = ""
    txtPayable.Text = ""
    txtBillNo.Text = ""
    txtLWF.Text = ""
    txtPayable.Text = ""
    TxtPFAmtComp.Text = ""
    txtPFEmp.Text = ""
    txtTCSAmt.Text = ""
    txtBillNo.Text = ""
    lblEmpid.Caption = ""
    
    dbcMonth.Enabled = True
    dbcYr.Enabled = True
    CmbContractor.Enabled = True
    CmbLocation.Enabled = True
End Sub
Private Sub Form_Load()
    Dim Cnndatabase As New ADODB.Connection
    txtDate.Value = Now
    dbcMonth.ListIndex = Month(Date) - 1
    Me.Top = 500
    Me.Left = 500
    dbcYr.Text = Year(Date)
    Cnndatabase = Xmain.gsDbDbf
    Dim mRecordSet As New ADODB.Recordset
    'Contractor Add
    mRecordSet.Open "Select Distinct Dft From Addons Where Subtype ='@E' And Fld = 'F005' And Branch ='HO0000'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
    If mRecordSet.EOF <> True Then
        Do While mRecordSet.EOF <> True
            CmbContractor.AddItem mRecordSet.Fields(0)
            mRecordSet.MoveNext
        Loop
    End If
    mRecordSet.Close
    'Location add
    mRecordSet.Open "Select Distinct Dft From Addons Where Subtype ='@E' And Fld = 'F007' And Branch ='HO0000'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
    If mRecordSet.EOF <> True Then
        Do While mRecordSet.EOF <> True
            CmbLocation.AddItem mRecordSet.Fields(0)
            mRecordSet.MoveNext
        Loop
    End If
    mRecordSet.Close
    'Create Table Contractor Comm
    Dim mSqlStr As String
    If FindValue("Select isnull(Name,'') from Sysobjects Where name = 'CVoucher'") = "" Then
        mSqlStr = "Create Table CVoucher (BillNo varchar(100),Mon nvarchar(10),Yr nVarchar(10),Contractor nVarchar(100),Location nVarchar(100),GrossSal Money,PFComp Money,Commision Money,Total1 Money,Food Money,Total2 Money,PFEmp Money,AdminC Money,Total3 Money,LWF Money,Total4 Money,TCSAmt Money,GrandTotal Money,CGST Money,SGST Money,CGSTMain Money,SGSTMain Money,NetPay Money,EntryDate DateTime,Empids text)"
        Xmain.gsDbDbf.Execute mSqlStr
    End If
    
 
    
    txtGrossSal.Text = ""
    txtAdminC.Text = ""
    txtCGST.Text = ""
    txtCGSTMain.Text = ""
    txtSGST.Text = ""
    txtSGSTMain.Text = ""
    TxtComm.Text = ""
    txtFood.Text = ""
    txtGrandTotal.Text = ""
    TxtTotal1.Text = ""
    txtTotal2.Text = ""
    txtTotal3.Text = ""
    txtTotal4.Text = ""
    txtLWF.Text = ""
    txtPayable.Text = ""
    TxtPFAmtComp.Text = ""
    txtPFEmp.Text = ""
    txtTCSAmt.Text = ""
    CmbLocation.Enabled = True
    CmbContractor.Enabled = True
    dbcMonth.Enabled = True
    dbcYr.Enabled = True
    CalcTotal
End Sub
Private Sub txtAbsent_LostFocus()
    If Val(txtPresent.Text) < Val(txtAbsent.Text) Then
        txtAbsent.SetFocus
        Exit Sub
    End If
    TxtActualDays.Text = Val(txtPresent.Text) - Val(txtAbsent.Text)
    If Val(txtRate.Text) = 0 Then
        TxtACommission.Text = Val(txtAbsent.Text) * 16
    Else
        TxtACommission.Text = Val(txtAbsent.Text) * Val(txtRate.Text)
    End If
    TxtACommission_LostFocus
End Sub
Private Sub TxtACommission_LostFocus()
    If Val(TxtPCommission.Text) < Val(TxtACommission.Text) Then
        TxtACommission.SetFocus
        Exit Sub
    End If
    TxtCommission.Text = Val(TxtPCommission.Text) - Val(TxtACommission.Text)
End Sub
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    On Error Resume Next
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function
Private Function CalcTotal()
    TxtTotal1.Text = Val(txtGrossSal.Text) + Val(TxtComm.Text) + Val(TxtPFAmtComp.Text)
    txtTotal2.Text = Val(TxtTotal1.Text) - Val(txtFood.Text)
    txtTotal3.Text = Val(txtTotal2.Text) + Val(txtPFEmp.Text) + Val(txtAdminC.Text)
    txtTotal4.Text = Val(txtTotal3.Text) + Val(txtLWF.Text)
    If CmbContractor.Text = "Pradip" Then
        txtTCSAmt.Text = Round(Val(txtTotal4.Text) * 1 / 100, 0)
        'txtTCSAmt.Text = Round(Val(txtTotal4.Text) * 0.75 / 100, 0)
    Else
        txtTCSAmt.Text = 0
    End If
    txtGrandTotal.Text = Val(txtTotal4.Text) + Val(txtTCSAmt.Text)
    
    If CmbContractor.Text = "Pradip" Then
        txtCGSTMain.Text = Round(Val(txtGrandTotal.Text) * 9 / 100, 0)
        txtSGSTMain.Text = Round(Val(txtGrandTotal.Text) * 9 / 100, 0)
        txtCGST.Text = Round(Val(txtCGSTMain.Text) * 1 / 100, 0)
        txtSGST.Text = Round(Val(txtCGSTMain.Text) * 1 / 100, 0)
    Else
        txtCGSTMain.Text = 0
        txtSGSTMain.Text = 0
        txtCGST.Text = 0
        txtSGST.Text = 0
    End If
    txtPayable.Text = Val(txtGrandTotal.Text) + Val(txtSGST.Text) + Val(txtCGST.Text)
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
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


Private Sub txtAdminC_Change()
CalcTotal
End Sub

Private Sub TxtComm_Change()
    CalcTotal
End Sub

Private Sub txtLWF_Change()
    CalcTotal
End Sub

Private Sub TxtPFAmtComp_Change()
    CalcTotal
End Sub

Private Sub XButton1_Click()
    Dim mRecordSetNew As New ADODB.Recordset, mrs As New ADODB.Recordset
    Dim mstr As String
    
    
    mstr = "Select Mon+' - ' +yr as Descr,BillNo,Convert(Varchar(10),EntryDate,103) as EntryDate,NetPay as Amt,Round(NetPay*9/100,0) as CGSTAmt,Round(NetPay*9/100,0) as SGSTAmt,Location as Plant," _
        & " NetPay+Round(NetPay*18/100,0) as TotalAmt,'' as AmtinWord,Contractor   from cvoucher Where Mon = '" + dbcMonth.Text + "' And Yr = '" + dbcYr.Text + "' And Contractor = '" + CmbContractor.Text + "' and EntryDate ='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'"
    If CmbLocation.Text <> "" Then
            mstr = mstr + " And Location = '" + CmbLocation.Text + "'"
    End If
    mRecordSetNew.Open mstr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
    If mRecordSetNew.EOF <> True Then
        Dim i As Integer
        i = 0
        Bill.TopMargin = 0.5
        Bill.BottomMargin = 0.5
        Bill.LeftMargin = 0.5
        Bill.RightMargin = 1.5
        Bill.Sections("Section1").Controls.Item("AmtWord").Caption = SpellNumber(mRecordSetNew!TotalAmt)
        Dim mSt As String
        Dim mCName As String
        
        mCName = ReadFile("\" + mRecordSetNew!Contractor + ".txt", App.Path)
        
        Dim mCompAdd  As String
        
        
        Bill.Sections("Section1").Controls.Item("LblCName1").Caption = mCName
        Dim mAdd As String
        
        mAdd = ReadFile1("\" + mRecordSetNew!Contractor + ".txt", App.Path)
        
        mAdd = Replace(mAdd, mCName, "")
        Bill.Sections("Section1").Controls.Item("LblAddress").Caption = mAdd
        Bill.Sections("Section1").Controls.Item("LblCName").Caption = "For , " + mCName
        
        Dim mC As String
        If UCase(mRecordSetNew!Contractor) = "PRADIP" Then
            If Trim(UCase(mRecordSetNew!Plant)) = "CHANDARDA PLANT" Then
                mC = mRecordSetNew!Contractor + "CompAddC"
            ElseIf Trim(UCase(mRecordSetNew!Plant)) = "CHANDARDA PLANT SEAMLESS" Then
                mC = mRecordSetNew!Contractor + "CompAddC"
            ElseIf Trim(UCase(mRecordSetNew!Plant)) = "F M D" Then
                mC = mRecordSetNew!Contractor + "CompAddC"
            ElseIf Trim(UCase(mRecordSetNew!Plant)) = "C D D" Then
                mC = mRecordSetNew!Contractor + "CompAddC"
            Else
                mC = mRecordSetNew!Contractor + "CompAdd"
            End If
        Else
            If Trim(UCase(mRecordSetNew!Plant)) = "CHANDARDA PLANT" Then
                mC = mRecordSetNew!Contractor + "CompAddC"
            ElseIf Trim(UCase(mRecordSetNew!Plant)) = "CHANDARDA PLANT SEAMLESS" Then
                mC = mRecordSetNew!Contractor + "CompAddC"
            ElseIf Trim(UCase(mRecordSetNew!Plant)) = "F M D" Then
                mC = mRecordSetNew!Contractor + "CompAddC"
            ElseIf Trim(UCase(mRecordSetNew!Plant)) = "C D D" Then
                mC = mRecordSetNew!Contractor + "CompAddC"
            Else
                mC = mRecordSetNew!Contractor + "CompAdd"
            End If
        End If
        
        
        mCompAdd = ReadFile1("\" + mC + ".txt", App.Path)
        
        Bill.Sections("Section1").Controls.Item("LblCompanyAddress").Caption = mCompAdd
        
        Bill.Sections("Section1").Controls.Item("LblChnd").Caption = ""
        
        If Trim(UCase(mRecordSetNew!Plant)) = "CHANDARDA PLANT" Then
            Bill.Sections("Section1").Controls.Item("LblChnd").Caption = "PLACE OF SUPPLY : CHANDARDA"
        ElseIf InStr(1, UCase(mRecordSetNew!Plant), "C D D") <> 0 Then
            Bill.Sections("Section1").Controls.Item("LblChnd").Caption = "PLACE OF SUPPLY : CHANDARDA"
        ElseIf InStr(1, UCase(mRecordSetNew!Plant), "F M D") <> 0 Then
            Bill.Sections("Section1").Controls.Item("LblChnd").Caption = "PLACE OF SUPPLY : CHANDARDA"
        ElseIf Trim(UCase(mRecordSetNew!Plant)) = "CHANDARDA PLANT SEAMLESS" Then
            Bill.Sections("Section1").Controls.Item("LblChnd").Caption = "PLACE OF SUPPLY : CHANDARDA"
        Else
            Bill.Sections("Section1").Controls.Item("LblChnd").Caption = "PLACE OF SUPPLY : THOL"
        End If
        
        Set Bill.DataSource = mRecordSetNew
        Bill.Show
    Else
        MsgBox "No Data Found", vbOKOnly + vbInformation
    End If
   ' mRecordSetNew.Close
End Sub
