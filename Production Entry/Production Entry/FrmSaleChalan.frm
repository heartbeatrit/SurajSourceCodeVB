VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmSaleChalan 
   BackColor       =   &H00FFFFC0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9780
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   15840
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmSaleChalan.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9780
   ScaleWidth      =   15840
   Begin VB.TextBox txtchlnqty 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      Enabled         =   0   'False
      Height          =   360
      Left            =   9600
      Locked          =   -1  'True
      TabIndex        =   51
      Top             =   8640
      Width           =   1335
   End
   Begin VB.TextBox txtChlnQty2 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   10920
      Locked          =   -1  'True
      TabIndex        =   50
      Top             =   8640
      Width           =   1335
   End
   Begin VB.ComboBox CmbExcise 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      ItemData        =   "FrmSaleChalan.frx":000C
      Left            =   1920
      List            =   "FrmSaleChalan.frx":0016
      Style           =   2  'Dropdown List
      TabIndex        =   48
      Top             =   1920
      Width           =   1455
   End
   Begin VB.Frame FrameWorkOrder 
      BackColor       =   &H00FFFFC0&
      BorderStyle     =   0  'None
      Height          =   975
      Left            =   4560
      TabIndex        =   33
      Top             =   1080
      Visible         =   0   'False
      Width           =   15495
      Begin VB.TextBox Text1 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         Height          =   360
         Left            =   3960
         Locked          =   -1  'True
         TabIndex        =   58
         Top             =   480
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.TextBox txtWOOrderDate 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8520
         TabIndex        =   46
         Top             =   600
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.TextBox txtWOOrderNo 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         Height          =   360
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   45
         Top             =   0
         Width           =   4815
      End
      Begin VB.TextBox txtLoss 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   12360
         TabIndex        =   42
         Top             =   120
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtWastage 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   9840
         TabIndex        =   40
         Top             =   120
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtMfg 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   7440
         TabIndex        =   38
         Top             =   120
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtRMIssue 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   5280
         TabIndex        =   36
         Top             =   120
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtWONumber 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         Height          =   360
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   35
         Top             =   480
         Width           =   2175
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Order Date"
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
         Left            =   7200
         TabIndex        =   47
         Top             =   600
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Order No."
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
         Left            =   0
         TabIndex        =   44
         Top             =   0
         Width           =   2175
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Consume"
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
         Left            =   11280
         TabIndex        =   43
         Top             =   120
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Wastage"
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
         Left            =   8880
         TabIndex        =   41
         Top             =   120
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Mfg."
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
         Left            =   6720
         TabIndex        =   39
         Top             =   120
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "RM Issue"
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
         TabIndex        =   37
         Top             =   120
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Planning Copy"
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
         Left            =   0
         TabIndex        =   34
         Top             =   480
         Width           =   2175
      End
   End
   Begin VB.TextBox txtValue 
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
      Left            =   3240
      TabIndex        =   32
      Top             =   8640
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   15
      Left            =   2760
      TabIndex        =   27
      Top             =   3720
      Width           =   15
   End
   Begin VB.ComboBox cmbType 
      BackColor       =   &H00FFFFFF&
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
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   26
      Top             =   600
      Width           =   3255
   End
   Begin VB.TextBox txtordqty 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      Height          =   360
      Left            =   6840
      TabIndex        =   25
      Top             =   8640
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmdProdAdd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Add New"
      Height          =   375
      Left            =   360
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   8640
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtitem 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1800
      TabIndex        =   21
      Top             =   9840
      Visible         =   0   'False
      Width           =   6975
   End
   Begin VB.CommandButton cmdProdDelete 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Delete"
      Height          =   375
      Left            =   2175
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   8640
      Width           =   855
   End
   Begin VB.CommandButton cmdProdEdit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Edit"
      Height          =   375
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   8640
      Width           =   855
   End
   Begin VB.TextBox TxtBatch 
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
      Height          =   360
      Left            =   10440
      TabIndex        =   17
      Top             =   2520
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.ComboBox CmbParty 
      BackColor       =   &H00FFFFFF&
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
      Left            =   6120
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   600
      Width           =   6855
   End
   Begin VB.TextBox txtSrl 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   1920
      TabIndex        =   15
      Top             =   1080
      Width           =   1575
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   5775
      Left            =   240
      TabIndex        =   8
      Top             =   2640
      Width           =   15375
      _ExtentX        =   27120
      _ExtentY        =   10186
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   16776960
      BackColorBkg    =   16777215
      AllowUserResizing=   3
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
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Frame framefooter 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   -120
      TabIndex        =   0
      Top             =   9240
      Width           =   16215
      Begin VB.CheckBox ChkSalesType 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Sales Type"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2280
         TabIndex        =   55
         Top             =   120
         Width           =   1455
      End
      Begin VB.ComboBox CmbSales 
         Enabled         =   0   'False
         Height          =   360
         Left            =   3840
         Style           =   2  'Dropdown List
         TabIndex        =   54
         Top             =   120
         Width           =   4935
      End
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   12240
         TabIndex        =   1
         Top             =   60
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "FrmSaleChalan.frx":0027
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   4588316
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   14445
         TabIndex        =   2
         Top             =   60
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmSaleChalan.frx":0581
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   4588316
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   13320
         TabIndex        =   3
         Top             =   60
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmSaleChalan.frx":0ADB
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   4588316
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   10800
         TabIndex        =   4
         Top             =   60
         Visible         =   0   'False
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "FrmSaleChalan.frx":1035
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   4588316
      End
      Begin XButtons.XButton cmdaddon 
         Height          =   465
         Left            =   240
         TabIndex        =   5
         Top             =   60
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&AddOn"
         Picture         =   "FrmSaleChalan.frx":158F
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   4588316
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   20000
         Y1              =   0
         Y2              =   0
      End
   End
   Begin XButtons.XButton cmdexit 
      Height          =   405
      Left            =   15400
      TabIndex        =   6
      Top             =   60
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "FrmSaleChalan.frx":4129
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   7668780
   End
   Begin SSLProd.datecontrol txtDocDate 
      Height          =   315
      Left            =   1920
      TabIndex        =   30
      Top             =   1515
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin VB.ListBox ListParty 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   6120
      MousePointer    =   1  'Arrow
      OLEDragMode     =   1  'Automatic
      Style           =   1  'Checkbox
      TabIndex        =   29
      Top             =   1080
      Visible         =   0   'False
      Width           =   6855
   End
   Begin VB.TextBox TxtOrdNumber 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   6120
      TabIndex        =   20
      Top             =   2520
      Width           =   2535
   End
   Begin VB.Label LblState 
      BackStyle       =   0  'Transparent
      Caption         =   "."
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
      Left            =   240
      TabIndex        =   65
      Top             =   2280
      Width           =   1095
   End
   Begin VB.Label LblIGSTAmt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   12240
      TabIndex        =   64
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Label LblCGSTAmt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   9360
      TabIndex        =   63
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Label LblSGSTamt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   6000
      TabIndex        =   62
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "IGST Amt"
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
      Left            =   11040
      TabIndex        =   61
      Top             =   2160
      Width           =   1095
   End
   Begin VB.Label Label19 
      BackStyle       =   0  'Transparent
      Caption         =   "CGST Amt"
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
      Left            =   7680
      TabIndex        =   60
      Top             =   2160
      Width           =   1095
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "SGST Amt"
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
      Left            =   4560
      TabIndex        =   59
      Top             =   2160
      Width           =   1095
   End
   Begin VB.Label LblAmt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   14040
      TabIndex        =   57
      Top             =   8640
      Width           =   1335
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "Amount :-"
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
      Left            =   12720
      TabIndex        =   56
      Top             =   8640
      Width           =   1095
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
      Left            =   13560
      TabIndex        =   53
      Top             =   600
      Width           =   330
   End
   Begin VB.Label LblCurrRate 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1.00"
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
      Left            =   14160
      TabIndex        =   52
      Top             =   600
      Width           =   420
   End
   Begin VB.Label LBLExcise 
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
      Height          =   255
      Left            =   240
      TabIndex        =   49
      Top             =   1920
      Width           =   1335
   End
   Begin VB.Shape Shape3 
      Height          =   615
      Left            =   240
      Top             =   8520
      Width           =   15375
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Type"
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
      Left            =   240
      TabIndex        =   31
      Top             =   600
      Width           =   975
   End
   Begin VB.Label lblPartyList 
      BackStyle       =   0  'Transparent
      Caption         =   "Associated Party List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4560
      TabIndex        =   28
      Top             =   1080
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label9 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Challan Qty."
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
      Left            =   8040
      TabIndex        =   24
      Top             =   8640
      Width           =   1335
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Pending Order Qty."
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
      Left            =   4200
      TabIndex        =   23
      Top             =   8640
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Label Label7 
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
      Height          =   375
      Left            =   9360
      TabIndex        =   14
      Top             =   2520
      Width           =   1455
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Item Name"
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
      Left            =   240
      TabIndex        =   13
      Top             =   9840
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Order No."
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
      Left            =   4560
      TabIndex        =   12
      Top             =   2520
      Width           =   1455
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Party Name"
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
      Left            =   4560
      TabIndex        =   11
      Top             =   600
      Width           =   2655
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Challan Date"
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
      Left            =   240
      TabIndex        =   10
      Top             =   1515
      Width           =   1815
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Challan No."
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
      Left            =   240
      TabIndex        =   9
      Top             =   1080
      Width           =   2175
   End
   Begin VB.Label LblHeading 
      BackStyle       =   0  'Transparent
      Caption         =   "Sales Challan Entry"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   60
      Width           =   5415
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   17055
   End
End
Attribute VB_Name = "FrmSaleChalan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mUnit As String, mUnit2 As String, mUnitRate As String
    Public mAltAddnew As String, mDelyAltaddnew As String
    Dim mTempItemAddon As String, mWoCOde As String
    Public mOA As String
    Public mRateon As String, mAltAdd As String, mDelyAdd As String
    Public mCurrName As String, mCurrRate As String, mCRate As String, mOrganiser As String, mPlanningCopy As String
    Dim a As String
    Dim wt As String, abc As String, mCode As String, mName As String, mOrdNumber As String
    Dim rsFind As New ADODB.Recordset
    Dim rsFind1 As New ADODB.Recordset
    Dim rsFind2 As New ADODB.Recordset
    Dim mVatCode As String, mPartycode As String, mItemCode As String
    Dim mRate As Currency, mDiscPer As Currency, mDiscAmt As Currency
    Public mPerUnit As String, mStore As String, mSalesMan As String, mBroker As String
    Dim mRow As Integer, Entrymode As String
    Dim mprefix As String, mtype As String, msrl As String, mYearCode As String
    Dim msqlstr As String, i As Integer, mOrdDate As String
    Dim mQty As Currency, mqty2 As Currency, mNetAmt As Currency, mTotAmt As Currency, mOAqty As Double, mValue As Double, mInvCGstAmt As Double, mInvSGstAmt  As Double, mInvIGstAmt As Double
    Dim mTaxCode As String, mTaxAmt As Currency, mAddTax As Currency
    Dim mTaxable As Currency, mPct As Currency, mWONumber As String
    Dim mCol As Integer, nOrd As String
    Public mRMIssueType As String, mRMItem As String, mFinishCode As String
    Public mFinalStore As String, mWType As String, mFinishType As String
            
Private Sub ChkSalesType_Click()
    If ChkSalesType.Value = 1 Then
        CmbSales.Enabled = True
    Else
        CmbSales.Enabled = False
    End If
End Sub

Private Sub cmbParty_Click()
    ListParty.Visible = False
    lblPartyList.Visible = False
End Sub

Private Sub cmbParty_LostFocus()
    If gCompany = "SURAJ" Then Exit Sub
    
    Dim PartyCode As String
    PartyCode = FindValue("Select HeadCode From Master Where Name = '" + cmbParty.text + "'")
    ListParty.Visible = True
    lblPartyList.Visible = True
    If PartyCode <> "" Then
        msqlstr = "Select Code,Name From Master  "
        msqlstr = msqlstr + " Where HeadCode='" + PartyCode + "' or Code='" + PartyCode + "' or Charindex(HeadCode,'" + PartyCode + "')<>0 or Charindex(Code,'" + PartyCode + "')<>0"
        msqlstr = msqlstr + " or HeadCode in (select Code from master c where Headcode='" + PartyCode + "' or HeadCode in (Select Headcode From Master Where Code = '" + PartyCode + "') or"
        msqlstr = msqlstr + " HeadCode in (Select code From Master Where HeadCode = '" + PartyCode + "')) or Code in (select Code from master c where Headcode='" + PartyCode + "' or"
        msqlstr = msqlstr + " HeadCode in (Select Headcode From Master Where Code = '" + PartyCode + "') or HeadCode in (Select code From Master Where HeadCode = '" + PartyCode + "') or"
        msqlstr = msqlstr + " Code in (Select code From Master Where HeadCode = '" + PartyCode + "')) And HeadCode <>'' Order By Name"
    
        rsFind.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
        If rsFind.EOF <> True Then
           rsFind.MoveFirst
           Do While rsFind.EOF <> True
              ListParty.AddItem rsFind.Fields(1)
              rsFind.MoveNext
           Loop
        End If
        rsFind.Close
    End If
End Sub

Private Sub cmbtype_Click()
    DefVarType
End Sub

Private Sub cmdAddon_Click()
     'FrmAddon.PickData1
     FrmAddon.mOAno = Left(Grid.TextMatrix(1, 9), 22) + Right(Grid.TextMatrix(1, 9), 6)
     If UCase(gEntrymode) = "EDIT" Then FrmAddon.GetDataEdit
     FrmAddon.Show vbModal
End Sub

Private Sub cmdcancel_Click()
    cmbParty.Enabled = True
    TxtOrdNumber.text = ""
    txtbatch.text = ""
    Grid.Rows = 2
    Grid.FixedRows = 1
        Grid.TextMatrix(1, 1) = ""
        Grid.TextMatrix(1, 2) = ""
        Grid.TextMatrix(1, 3) = ""
        Grid.TextMatrix(1, 4) = ""
        Grid.TextMatrix(1, 5) = ""
        Grid.TextMatrix(1, 6) = ""
        Grid.TextMatrix(1, 7) = ""
        Grid.TextMatrix(1, 8) = ""
        Grid.TextMatrix(1, 9) = ""
        Grid.TextMatrix(1, 10) = ""
        Grid.TextMatrix(1, 11) = ""
        Grid.TextMatrix(1, 12) = ""
        Grid.TextMatrix(1, 13) = ""
        Grid.TextMatrix(1, 14) = ""
        Grid.TextMatrix(1, 15) = ""
        Grid.TextMatrix(1, 16) = ""
        Grid.TextMatrix(1, 17) = ""
        Grid.TextMatrix(1, 18) = ""
        Grid.TextMatrix(1, 19) = ""
        Grid.TextMatrix(1, 20) = ""
        Grid.TextMatrix(1, 21) = ""
        Grid.TextMatrix(1, 22) = ""
End Sub

Private Sub cmdExit_Click()
    Unload FrmSaleChalan
    DropTable mTempItemAddon
    'DropTable mTempStock
    'DropTable mTempAlloc
    'Unload FrmTimeValidate
    Unload FrmItemAddon
    Unload frmmain
    Unload FrmAddon
End Sub

Private Sub cmdProdDelete_Click()
    If Grid.Rows = 2 Then
        Grid.TextMatrix(1, 1) = ""
        Grid.TextMatrix(1, 2) = ""
        Grid.TextMatrix(1, 3) = ""
        Grid.TextMatrix(1, 4) = ""
        Grid.TextMatrix(1, 5) = ""
        Grid.TextMatrix(1, 6) = ""
        Grid.TextMatrix(1, 7) = ""
        Grid.TextMatrix(1, 8) = ""
        Grid.TextMatrix(1, 9) = ""
        Grid.TextMatrix(1, 10) = ""
        Grid.TextMatrix(1, 11) = ""
        Grid.TextMatrix(1, 12) = ""
        Grid.TextMatrix(1, 13) = ""
        Grid.TextMatrix(1, 14) = ""
        Grid.TextMatrix(1, 15) = ""
        Grid.TextMatrix(1, 16) = ""
        Grid.TextMatrix(1, 17) = ""
        Grid.TextMatrix(1, 18) = ""
        Grid.TextMatrix(1, 19) = ""
        Grid.TextMatrix(1, 20) = ""
        Grid.TextMatrix(1, 21) = ""
        Grid.TextMatrix(1, 22) = ""
        'Grid.TextMatrix(1, 23) = ""
    Else
        Grid.RemoveItem Grid.RowSel
    End If
End Sub

Private Sub cmdProdEdit_Click()
    mRow = Grid.RowSel
    'mCol = Grid.ColSel
    With FrmItemAddon
        .mItemCode = Grid.TextMatrix(mRow, 2)
        .mOrdno = Grid.TextMatrix(mRow, 9)
        .mSno = Grid.TextMatrix(mRow, 1)
        .SetData
        If UCase(gEntrymode) = "ADD" Then
            .PickData
        End If
        .Show vbModal
    End With
End Sub
Private Sub cmdsave_Click()
    mtype = Mid(CmbType.text, 1, 3)
    gType = mtype
    If UCase(gEntrymode) = "DELETE" Then
        DeleteTransaction
        Exit Sub
    End If
    If cmbParty.text = "" Then
        MsgBox "Dear " + gUser + ", No Party selected", vbOKOnly + vbInformation
        cmbParty.SetFocus
        Exit Sub
    End If
    
    If ChkSalesType.Value = 1 And CmbSales.text = "" Then
        MsgBox "Dear " + gUser + ", Invoice Type not selected", vbOKOnly + vbInformation
        CmbSales.SetFocus
        Exit Sub
    End If
    
    'This Validation Compare with Order Qty 05-Oct-2012
'    Dim r As Integer, mOrderNumber As String, mQtyGrid As Double
'    For r = 1 To Grid.Rows
'        If InStr(mOrderNumber, Grid.TextMatrix(r, 9)) = 0 Then
'             mOrderNumber = Grid.TextMatrix(r, 9)
'             mQtyGrid = Grid.TextMatrix(r, 4)
'        Else
'             mQtyGrid = mQtyGrid + Grid.TextMatrix(r, 4)
'        End If
'
        
'        Dim mOAQty As Double
'        mOAQty = FindValue("Select Sum(Isnull(Pending,0)) From Ordersstk Where Branch ='" + gBranch + "' And Yearcode+type+Prefix+Sno+Srl in  (" + txtWOOrderNo.text + ")")
'
'        If Dir(App.Path + "\OATolerance.Inf") <> "" Then
'            Dim mTolRance As String
'            mTolRance = ReadFile(App.Path + "\OATolerance.Inf", "")
'        Else
'            mTolRance = 0
'        End If
'
'        If Val(mTolRance) <> 0 Then mTolRance = Val(mOAQty * mTolRance) / 100
'
'        If mQty > mOAQty + Val(mTolRance) Then
'            MsgBox "Dear " + gUser + ", Challan Qty not allowed more than order Qty", vbOKOnly + vbInformation
'            Exit Sub
'        End If
   'Next
    
    If CmbExcise.text = "" Then
        MsgBox "Dear " + gUser + ", Excise per not selected", vbOKOnly + vbInformation
        CmbExcise.SetFocus
        Exit Sub
    End If
    
    If gCompany = "SURAJ" Then
        If txtWOOrderNo.text = "" Then
            MsgBox "Dear " + gUser + ", No Order found.", vbOKOnly + vbInformation
            Exit Sub
        End If
    Else
        If TxtOrdNumber.text = "" Then
            MsgBox "Dear " + gUser + ", No Order found.", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    If gCompany <> "SURAJ" Then
        If Grid.Rows < 3 Then
            MsgBox "No Batch entered", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    
    If CmbType.text = "" Then
        MsgBox "No Tr.Type selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    'gYearcode = "0010104" + Format(txtDocDate.mDocDate, "yyyy")
    Dim mStart As String, mEnd As String, mWid As String
    Dim mvauto As String
    If UCase(Entrymode) = "ADD" Then
        txtsrl.text = FindDocno("select isnull(max(srl),'') as srl from stock where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' And  type='" + gType + "' and prefix='" + mprefix + "'")
        mWid = FindData("DocTypes", "DocWidth", "Code='" + gType + "' and Branch='" + gBranch + "'")
            txtsrl.text = PAD(txtsrl.text, Val(mWid), "0")
                mStart = FindData("DocTypes", "LimitFrom", "Code='" + gType + "' and Branch='" + gBranch + "'")
                mEnd = FindData("DocTypes", "LimitTo", "Code='" + gType + "' and Branch='" + gBranch + "'")
                mvauto = FindData("DocTypes", "VAuto", "Code='" + gType + "' and Branch='" + gBranch + "'")
                If Val(mStart) > Val(txtsrl.text) Then txtsrl.text = mStart
                If mvauto = "N" Then
                    txtsrl.text = ""
                    With frmdocnoNew
                        .mtype = gType
                        .mprefix = mprefix
                        .mtable = "Stock"
                        .mDocDate = txtDocDate.mDocDate
                        .Show vbModal
                        If .Tag <> "" Then
                            txtsrl.text = .Tag
                            If Val(mStart) < Val(txtsrl.text) Then txtsrl.text = mStart
                        End If
                    End With
                    Unload frmdocnoNew
                End If
                
                If txtsrl.text = "" Then
                    Exit Sub
                End If
            
            If txtsrl.text = "" Then txtsrl.text = "001"
            If (Val(txtsrl.text) + 1) > 99 And (Val(txtsrl.text) + 1) < 1000 Then txtsrl.text = Trim(Str(Val(txtsrl.text) + 1))
            If (Val(txtsrl.text) + 1) > 9 And (Val(txtsrl.text) + 1) < 100 Then txtsrl.text = "0" + Trim(Str(Val(txtsrl.text) + 1))
            If (Val(txtsrl.text) + 1) < 10 Then txtsrl.text = "00" + Trim(Str(Val(txtsrl.text) + 1))
       SaveData
    Else
        SaveData
    End If
End Sub
Private Function SaveData()
    Dim rssales As New ADODB.Recordset
    Dim mAmt As Currency, mTouchValue As Currency, n As Integer, mSno As String
    
    mTouchValue = TouchValueGet
    If gCompany = "SURAJ" Then
        If txtWOOrderNo.text = "" Then
            MsgBox "Dear " + gUser + ", No Order found.", vbOKOnly + vbInformation
            Exit Function
        End If
    Else
        If TxtOrdNumber.text = "" Then
            MsgBox "Dear " + gUser + ", No Order found.", vbOKOnly + vbInformation
            Exit Function
        End If
    End If
    
    If UCase(gEntrymode) = "ADD" Then
        msrl = GetSnoIncrease("", 6, "Sales", "Srl", "Type='" + mtype + "' and Branch='" + gBranch + "' and YearCode='" + gYearcode + "'")
        txtsrl.text = msrl
    End If
    
    CnnDatabase.BeginTrans
    Dim mCond As String, m As Integer
    
    mCond = " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + mprefix + "' and srl='" + msrl + "'"
    mPartycode = FindValue("select code from Master where name='" + cmbParty.text + "' and Flag='L'")
    mAmt = Round(Val(txtchlnqty.text) * Val(mAmt), 0)
    
    If gEntrymode <> "Add" Then
        DeleteData "Sales", "", mCond
        DeleteData "Stock", "", mCond
        DeleteData "StockExcise", "", mCond
        DeleteData "AddonOC", "", mCond
        DeleteData "Addon@d", "", mCond
    End If
    
    'Sales Table Append
    OpenRsAdd rssales, "Sales", ""
    With rssales
        .AddNew
        NullValueChange rssales
        !YearCode = gYearcode
        !MainType = "SL"
        !SubType = "OC"
        !Type = mtype
        !Prefix = mprefix
        If UCase(gEntrymode) = "ADD" Then
            !srl = txtsrl.text
        Else
            !srl = msrl
        End If
        !Code = mPartycode
        !Docdate = txtDocDate.mDocDate
        !Code = mPartycode
        !CurrName = LblCurrName.Caption
        '!CurrRate = 1
        !CurrRate = Val(LblCurrRate.Caption)
        !Docdate = txtDocDate.mDocDate
        mAmt = 0
        For i = 1 To Grid.Rows - 1
            mAmt = mAmt + Val(Grid.TextMatrix(i, 18))
        Next
        
        !Amt1 = Round(Val(mAmt), 0)
        !Val1 = Round(Val(mAmt), 0)
        
        Dim mData As New ADODB.Recordset
        On Error Resume Next
        OpenRsView mData, "Orders", "Branch = '" + gBranch + "' And Yearcode+Type+prefix = '" + Left(Grid.TextMatrix(1, 9), 22) + "' And Srl = '" + Right(Grid.TextMatrix(1, 9), 6) + "' ", "", "*"
        If mData.EOF <> True Then

            !Amt2 = mData!Amt2
'            !Amt3 = mData!Amt3
'            !Amt4 = mData!Amt4
'            !Amt5 = mData!Amt5
'            !Amt6 = mData!Amt6
'            !Amt7 = mData!Amt7
            !Amt8 = mData!Amt8
'            !Amt9 = mData!Amt9
'            !Amt10 = mData!Amt10
'            !Amt11 = mData!Amt11
'            !Amt12 = mData!Amt12
'            !Amt13 = mData!Amt13
'            !Amt14 = mData!Amt14
'            !Amt15 = mData!Amt15
'            !Amt16 = mData!Amt16
'            !Amt17 = mData!Amt17
'            !Amt18 = mData!Amt18
'            !Amt19 = mData!Amt19
'            !Amt20 = mData!Amt20
'            !Amt21 = mData!Amt21
'            !Amt22 = mData!Amt22
'            !Amt23 = mData!Amt23
'            !Amt24 = mData!Amt24
'            !Amt25 = mData!Amt25
'            !Amt26 = mData!Amt26
'            !Amt27 = mData!Amt27
'
'
'
            !Val2 = mData!Val2
'            !Val3 = mData!Val3
'            !Val4 = mData!Val4
'            !Val5 = mData!Val5
'            !Val6 = mData!Val6
'            !Val7 = mData!Val7
            !Val8 = mData!Val8
'            !Val9 = mData!Val9
'            !Val10 = mData!Val0
'            !Val11 = mData!Val1
'            !val12 = mData!val12
'            !val13 = mData!val13
'            !val14 = mData!val14
'            !val15 = mData!val15
'            !val16 = mData!val16
'            !val17 = mData!val17
'            !val18 = mData!val18
'            !val19 = mData!val19
'            !val20 = mData!val20
'            !val21 = mData!val21
'            !val22 = mData!val22
'            !val23 = mData!val23
'            !val24 = mData!val24
'            !val25 = mData!val25
'            !val26 = mData!val26
'            !val27 = mData!val27

        End If
        mData.Close
        '!TaxAmt = mTaxAmt
        '!taxcode = mTaxCode
        !Qty = Val(Val(txtchlnqty.text) * -1)
        !taxable = mAmt
        !Amt = Round(Val(LblAmt.Caption), 0)
        !SGSTAmt = Round(Val(LblSGSTamt.Caption), 0)
        !CGSTAmt = Round(Val(LblCGSTAmt.Caption), 0)
        !IGSTAmt = Round(Val(LblIGSTAmt.Caption), 0)
        !Branch = gBranch
        !SalesMan = mSalesMan
        !Chlndate = txtDocDate.mDocDate
        !TouchValue = mTouchValue
        !DelyCode = mPartycode
        !AmtType = "0"
        !BrAmtType = "FOB"
        !HWserial = gHWSerial
        !HWserial2 = gHWSerial2
        !Party = mPartycode
        !Qty2 = mqty2 * -1
        !Authorise = "A00"
        !Authids = gUser
        !EnteredBy = gUser
        !AltAddress = mAltAddnew
        !DelyAltAdd = mDelyAltaddnew
         .Update
    End With
    rssales.Close
    
    mSno = ""
    
    'Stock Table Append
    Dim mFirstSno As Boolean, mAlloc As String, mArr() As String
    OpenRsAdd rssales, "Stock", ""
    With rssales
        For i = 1 To Grid.Rows - 1
            If Val(Grid.TextMatrix(i, 4)) <> 0 And Grid.TextMatrix(i, 2) <> "" Then
                'mSno = FindSno(Trim(Str(Val(mSno) + 1)))
                mSno = GetSnoIncrease(mSno, 5)
                .AddNew
                NullValueChange rssales
                !YearCode = gYearcode
                !MainType = "SL"
                !SubType = "OC"
                !Type = mtype
                !Prefix = mprefix
                If UCase(gEntrymode) = "ADD" Then
                !srl = txtsrl.text
                Else
                !srl = msrl
                End If
                !Code = Grid.TextMatrix(i, 2)
                !Sno = mSno
                !Docdate = txtDocDate.mDocDate
                !Party = mPartycode
                If mFirstSno = False Then
                    !FirstSNo = 1
                    mFirstSno = True
                Else
                    !FirstSNo = 0
                End If
                !FreeQty = 0
                'add by ritesh on 14-Jul-2011
                !wt = Val(Grid.TextMatrix(i, 5))
                !CurrName = LblCurrName.Caption
                !CurrRate = Val(Grid.TextMatrix(i, 22))
                !Docdate = txtDocDate.mDocDate
                !Qty = Val(Grid.TextMatrix(i, 4) * -1)
                !Qty2 = Val(Grid.TextMatrix(i, 6) * -1)
                !zQty = !Qty * -1
                !Disc = Val(Grid.TextMatrix(i, 13))
                !DiscAmt = Val(Grid.TextMatrix(i, 12))
                'mamt = Round(Abs(Val(Grid.TextMatrix(i, 18))), 2) * Val(!CurrRate)
                !Amt = Val(Grid.TextMatrix(i, 32)) * -1
                !exciseas = 2
                !Store = mStore
                !OrdNumber = Grid.TextMatrix(i, 9)
                If FindValue("Select isnull(ItemType,'') From Itemmaster Where Code='" + !Code + "'") = "I" Then
                    !Notinstock = 0
                Else
                    !Notinstock = 1
                End If
                
                
                !TaxAmt = Round(mAmt * mPct / 100, 2)
                !HSNCode = Grid.TextMatrix(i, 25)
                
                !SGSTRate = Val(Grid.TextMatrix(i, 26))
                !SGSTAmt = Val(Grid.TextMatrix(i, 27))
                !CGSTRate = Grid.TextMatrix(i, 28)
                !CGSTAmt = Grid.TextMatrix(i, 29)
                !IGSTrate = Grid.TextMatrix(i, 30)
                !IGSTAmt = Grid.TextMatrix(i, 31)
                !taxable = Val(Grid.TextMatrix(i, 18))
                
                !Branch = gBranch
                !SalesMan = mSalesMan
                !rateper = 1
                !MRP = 0
                !Batch = ""
                !ExpDate = txtDocDate.mDocDate
                !mfgdate = txtDocDate.mDocDate
                !Chlndate = txtDocDate.mDocDate
                !OrdDate = txtDocDate.mDocDate
                !Pending = Val(Grid.TextMatrix(i, 4)) * -1
                !InvoiceQty = Val(Grid.TextMatrix(i, 4))
                !NewRateEntry = Val(Grid.TextMatrix(i, 10))
                !CRate = Val(Grid.TextMatrix(i, 11))
                !factor = Grid.TextMatrix(i, 7)
                !ZQty1 = Val(Grid.TextMatrix(i, 4) * -1)
                !QCDone = 1
                !Authorise = "A00"
                
                !PerUnit = Grid.TextMatrix(i, 14)
                
                !unit = Grid.TextMatrix(i, 16)
                !Unit2 = Grid.TextMatrix(i, 17)
                !TouchValue = mTouchValue
                '!DelyCode = mPartyCode
                '!BrAmtType = "FOB"
                !HWserial = gHWSerial
                !HWserial2 = gHWSerial2
                !Narr = Grid.TextMatrix(i, 10)
                If UCase(!CurrName) <> "INR" Then
                    !unitRate = Val(Grid.TextMatrix(i, 8))
                    !Rate = Val(!CRate) * Val(!CurrRate)
                    !NewRate = !Rate
                Else
                    !unitRate = Val(Grid.TextMatrix(i, 8))
                    !Rate = Val(Grid.TextMatrix(i, 11))
                    !NewRate = Val(Grid.TextMatrix(i, 11))
                End If
                
                If gCompany = "SURAJ" Then
                    !WoNumber = Grid.TextMatrix(i, 21)
                    !OrdNumber = Grid.TextMatrix(i, 9)
                End If
                
                'If Grid.Cols = 21 Or Grid.Cols = 23 Or Grid.Cols = 25 Or Grid.Cols = 33 Then
                    mAlloc = Grid.TextMatrix(i, 20)
                    If Grid.TextMatrix(i, 20) <> "" Then
                        If mAlloc <> "" Then
                            mArr = Split(mAlloc, "^")
                            For n = 0 To UBound(mArr())
                                If InStr(mArr(n), "~") <> 0 Then
                                    rssales.Fields(Mid(mArr(n), 1, InStr(mArr(n), "~") - 1)).Value = Mid(mArr(n), InStr(mArr(n), "~") + 1)
                                End If
                            Next
                        End If
                    End If
                'End If
                .Update
            End If
        Next
        .Close
    End With
    
    
    If UCase(gEntrymode) = "ADD" Then
        msrl = txtsrl.text
    Else
        txtsrl.text = msrl
    End If

    FrmAddon.SaveData gYearcode, "SL", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(txtDocDate.mDate)
    
    
    'FrmAddon.SaveData gYearcode, "SL", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(txtDocDate.mDate)
    FrmItemAddon.SaveData gYearcode, "SL", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(txtDocDate.mDocDate)
    
    'Stock Excise
    'If "ABC" = "123" Then
        
    If CmbExcise.text <> "None" Then
    Dim rsExcise As New ADODB.Recordset
        OpenRsAdd rsExcise, "StockExcise", ""
        With rsExcise
            For i = 1 To Grid.Rows - 1
                If Val(Grid.TextMatrix(i, 4)) <> 0 And Grid.TextMatrix(i, 2) <> "" Then
                    .AddNew
                    'NullValueCheck rsExcise
                    NullValueChange rsExcise
                    .Fields("YearCode") = gYearcode
                    .Fields("Branch") = gBranch
                    .Fields("Type") = gType
                    .Fields("Prefix") = mprefix
                    If UCase(gEntrymode) = "ADD" Then
                        .Fields("Srl") = msrl
                    Else
                        .Fields("Srl") = txtsrl.text
                    End If
                    .Fields("Sno") = Grid.TextMatrix(i, 1)
                    .Fields("Code") = Grid.TextMatrix(i, 2)
                    .Fields("Qty") = Val(Grid.TextMatrix(i, 4) * -1)
                    If mFirstSno = False Then
                        !FirstSNo = 1
                        mFirstSno = True
                    Else
                        !FirstSNo = 0
                    End If
                    '.Fields("AssRate") = rsStock.Fields("Rate")
                    '.Fields("AssAmt") = rsStock.Fields("amt")
                    '.Fields("ExcRate") = Val(txtexcrate.text)
                    '.Fields("ExcAmt") = Round(rssales.Fields("amt") * Val(txtexcrate.text) / 100, 2)
                    '.Fields("ExcInvNo") = TxtSlipNO.text
                    '.Fields("TotExcAmt") = Val(txtexcise.text)
                    '.Fields("TotExcRate") = Val(txtexcrate.text)
                    '.Fields("TotAssAmt") = Val(txtassessable.text)
                    'Dim xexciseas As String
                    'If FrmSubCont.cmbExciseType.text = "EXCISABLE" Then
                    Dim xexciseas As String
                    xexciseas = 2
                    'Else
                    '     xexciseas = 0
                    'End If
                    '.Fields("CessAmt") = Round(!ExcAmt * Val(txtexcrate.text) / 100, 2)
                    '.Fields("SHECessAmt") = Round(!ExcAmt * Val(txtshsrate.text) / 100, 2)
                    .Fields("ExciseAs") = 2
                    .Fields("MainType") = "SL"
                    .Fields("SubType") = "OC"
                    .Fields("DocDate") = txtDocDate.mDocDate
                    '.Fields("Excise000009993") = Val(txtexcise.text)
                    .Fields("Excise000100000") = 0
                    .Fields("Excise000009987") = 0
                    '.Fields("Excise000009998") = Val(txtexcise.text)
                    .Fields("Excise000009995") = 0
                    .Fields("Excise000009999") = 0
                    '.Fields("ECCode") = mexciseas
                    '.Fields("ExciseRebate") = IIf(chkclaim.Value = 1, 1, 0)
                    .Fields("IsNotExcise") = 0
                    Dim mtariff As String
                    mtariff = FindValue("select tariff from itemmaster where code='" + Grid.TextMatrix(i, 2) + "'")
                    .Fields("Tariff") = IIf(mtariff <> "", mtariff, "")
                    .Fields("TouchValue") = mTouchValue
                    .Fields("Authorise") = "A00"
                    '.Fields("AuthIds") =
                    .Fields("Qty2") = !Qty2 = Val(Grid.TextMatrix(i, 6) * -1)
                    .Fields("Unit2") = IIf(gType = "OCL", "KGS", "NOS")
                    .Fields("Unit") = "KGS"
                    .Fields("Rate") = !Rate = Val(Grid.TextMatrix(i, 10))
                    .Fields("HWSerial") = gHWSerial
                    .Fields("ExcDate") = txtDocDate.mDocDate
                    .Fields("TotQty") = Val(txtchlnqty.text)
                    '.Fields("ExciseReason") = IIf(txtreason.text <> "", txtreason.text, "")
                    '.Fields("ReasonType") = cmbreason.ListIndex
                    .Fields("ExcUnits") = ""
                    .Fields("RateType") = 0
                    .Fields("AmoRate") = 0
                    .Fields("cRate") = 0
                    '.Fields("Cess") = Val(txtcessrate.text)
                    '.Fields("TotCessAmt") = Val(txtcess.text)
                    '.Fields("TotCess") = Val(txtcessrate.text)
                    '.Fields("BEDAmt") = Val(txtexcise.text)
                    '.Fields("TotBEDAmt") = Val(txtexcise.text)
                    .Fields("Excise000009986") = 0
                    .Fields("Excise000100006") = 0
                    .Fields("MRPRate") = 0
                    .Fields("AbtRate") = 0
                    .Fields("AssRateOrg") = 0
                    .Fields("QtyEqsn") = ""
                    .Fields("Excise000009985") = 0
                    .Fields("Excise000100007") = 0
                    .Fields("HWSERIAL2") = gHWSerial2
                    .Fields("Excise000009983") = 0
                    .Fields("Excise000009984") = 0
                    '.Fields("SHECess") = Val(txtshsrate.text)
                    '.Fields("TotSHECess") = Val(txtshsrate.text)
                    '.Fields("TotSHECessAmt") = Val(txtshscess.text)
                    .Fields("ADC") = 0
                    .Fields("ADCAmt") = 0
                    .Fields("Excise000100010") = 0
                    .Fields("TotADC") = 0
                    .Fields("TotADCAmt") = 0
                    .Fields("Excise000009988") = 0
                    '.Fields("EnteredBy") = ""
                    .Fields("Excise000009971") = 0
                    .Fields("Excise000009972") = 0
                    .Fields("Excise000009973") = 0
                    .Fields("Excise000009974") = 0
                    .Fields("Excise000009975") = 0
                    .Fields("Excise000009978") = 0
                    .Fields("Excise000009979") = 0
                    .Fields("Excise000100011") = 0
                    .Fields("ExcRate") = Val(12.5)
                    .Fields("TotExcRate") = Val(12.5)
                    .Fields("AssRate") = Val(12.5)
                       
                    '.Fields("Excise000100012") = Val(txtshscess.text)
                    '.Fields("Excise000100013") = Val(txtcess.text)
                    .Update
                End If
            Next
        .Close
        End With
    End If
    
    CnnDatabase.CommitTrans
    
    Dim mUpdate As New ADODB.Recordset
    Dim m1 As New ADODB.Recordset
    
    
    If CmbSales.text <> "" And ChkSalesType.Enabled = True Then
        Dim mlinksalesSrl As String
        Dim mSalestype As String, mSalessrl As String, mSalesSubType As String
        
        mSalestype = Left(CmbSales.text, 3)
        mSalesSubType = FindValue("Select Subtype From Doctypes Where Branch = '" + gBranch + "' And Code = '" + mSalestype + "'")
        mPartycode = FindValue("select code from Master where name='" + cmbParty.text + "' and Flag='L'")
        
        Dim mStart As String, mEnd As String, mWid As String, mvauto As String
        Dim mLPrefix As String
                
        If UCase(gEntrymode) = "ADD" Then
                mSalessrl = FindValue("Select Isnull(Max(Replace(Srl,'T/Dom/','')),0) From Stock  Where Branch = '" + gBranch + "' And YearCode = '" + gYearcode + "' And Type = '" + mSalestype + "'")
                mWid = FindData("DocTypes", "DocWidth", "Code='" + mSalestype + "' and Branch='" + gBranch + "'")
                'mSalessrl = PAD(mSalessrl, Val(mWid), "0")
                
                mStart = FindData("DocTypes", "LimitFrom", "Code='" + mSalestype + "' and Branch='" + gBranch + "'")
                mEnd = FindData("DocTypes", "LimitTo", "Code='" + mSalestype + "' and Branch='" + gBranch + "'")
                     mLPrefix = FindData("DocTypes", "PrefixConst", "Code='" + mSalestype + "' and Branch='" + gBranch + "'")
                
                mvauto = FindData("DocTypes", "vauto", "Code='" + mSalestype + "' and Branch='" + gBranch + "'")
                
                If Val(mStart) > Val(mSalessrl) Then mSalessrl = mStart
                If mvauto = "N" Then
                    mSalessrl = ""
                    With frmdocnoNew
                        .mtype = mSalestype
                        .mprefix = mprefix
                        .mtable = "Stock"
                        .mDocDate = txtDocDate.mDocDate
                        .Show vbModal
                        If .Tag <> "" Then
                            mSalessrl = .Tag
                            If Val(mStart) < Val(mSalessrl) Then mSalessrl = mStart
                        End If
                    End With
                    Unload frmdocnoNew
                End If
                
                If mSalessrl = "" Then
                    Exit Function
                End If
            
            If mSalessrl = "" Then
                mSalessrl = "001"
            Else
                mSalessrl = mSalessrl + 1
            End If
            If (Val(mSalessrl)) > 99 And (Val(mSalessrl)) < 1000 Then mSalessrl = Trim(Str(Val(mSalessrl)))
            If (Val(mSalessrl)) > 9 And (Val(mSalessrl)) < 100 Then mSalessrl = "0" + Trim(Str(Val(mSalessrl)))
            If (Val(mSalessrl)) < 10 Then mSalessrl = "00" + Trim(Str(Val(mSalessrl)))
            mSalessrl = LTrim(RTrim(mLPrefix)) + LTrim(RTrim(mSalessrl))
            
           ' MsgBox " " + mSalessrl + "", vbOKOnly + vbInformation
       Else
            mlinksalesSrl = FindValue("Select Srl From Stock Where Yearcode = '" + gYearcode + "' And Left(Agreementnumber,11) = '" + gYearcode + "' And substring(Agreementnumber,12,3) = '" + mtype + "' And substring(Agreementnumber,15,8) ='" + mprefix + "' And Right(Agreementnumber,6) ='" + msrl + "'")
            If mlinksalesSrl = "" Then
                 mlinksalesSrl = FindValue("Select Isnull(Max(Replace(Srl,'T/Dom/','')),0) From Stock  Where Branch = '" + gBranch + "' And YearCode = '" + gYearcode + "' And Type = '" + mSalestype + "'")
                 mSalessrl = mlinksalesSrl
                 
                 mWid = FindData("DocTypes", "DocWidth", "Code='" + mSalestype + "' and Branch='" + gBranch + "'")
                 
                 'mSalessrl = PAD(mSalessrl, Val(mWid), "0")
                     mStart = FindData("DocTypes", "LimitFrom", "Code='" + mSalestype + "' and Branch='" + gBranch + "'")
                     mEnd = FindData("DocTypes", "LimitTo", "Code='" + mSalestype + "' and Branch='" + gBranch + "'")
                     mLPrefix = FindData("DocTypes", "PrefixConst", "Code='" + mSalestype + "' and Branch='" + gBranch + "'")
                     
                     If Val(mStart) > Val(mSalessrl) Then mSalessrl = mStart
                     If mvauto = "N" Then
                         mSalessrl = ""
                         With frmdocnoNew
                             .mtype = mSalestype
                             .mprefix = mprefix
                             .mtable = "Stock"
                             .mDocDate = txtDocDate.mDocDate
                             .Show vbModal
                             If .Tag <> "" Then
                                 mSalessrl = .Tag
                                 If Val(mStart) < Val(mSalessrl) Then mSalessrl = mStart
                             End If
                         End With
                         Unload frmdocnoNew
                     End If
                     If mSalessrl = "" Then
                         Exit Function
                     End If
                 If mSalessrl = "" Then
                    mSalessrl = "001"
                 Else
                    mSalessrl = mSalessrl + 1
                 End If
                 
                 
                 'If (Val(mSalessrl) + 1) > 99999 And (Val(mSalessrl) + 1) < 1000000 Then mSalessrl = Trim(Str(Val(mSalessrl) + 1))
                 'If (Val(mSalessrl) + 1) > 9999 And (Val(mSalessrl) + 1) < 100000 Then mSalessrl = "0" + Trim(Str(Val(mSalessrl) + 1))
                 'If (Val(mSalessrl) + 1) > 999 And (Val(mSalessrl) + 1) < 10000 Then mSalessrl = "00" + Trim(Str(Val(mSalessrl) + 1))
                 If (Val(mSalessrl)) > 99 And (Val(mSalessrl)) < 1000 Then mSalessrl = Trim(Str(Val(mSalessrl)))
                 If (Val(mSalessrl)) > 9 And (Val(mSalessrl)) < 100 Then mSalessrl = "0" + Trim(Str(Val(mSalessrl)))
                 If (Val(mSalessrl)) < 10 Then mSalessrl = "00" + Trim(Str(Val(mSalessrl)))
                 
                 LTrim (RTrim(mLPrefix)) + LTrim(RTrim(mSalessrl))
                 
                 mlinksalesSrl = mSalessrl
                 
                 
               ' MsgBox " " + mSalessrl + "", vbOKOnly + vbInformation
            End If
       End If
       
       mCond = " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + mSalestype + "' and Prefix='" + mprefix + "' and srl='" + mSalessrl + "'"
       
        If UCase(gEntrymode) <> "ADD" Then
            DeleteData "Sales", "", mCond
            DeleteData "Stock", "", mCond
            DeleteData "StockExcise", "", mCond
            If mSalesSubType = "XS" Then
                DeleteData "AddonXS", "", mCond
            Else
                DeleteData "AddonRS", "", mCond
            End If
            DeleteData "Addon@d", "", mCond
        End If
        
        OpenRsAdd rssales, "Sales", ""
        With rssales
            .AddNew
            NullValueChange rssales
            !YearCode = gYearcode
            !MainType = "SL"
            !SubType = mSalesSubType
            !Type = mSalestype
            !Prefix = mprefix
            If UCase(gEntrymode) = "ADD" Then
              !srl = mSalessrl
            Else
              !srl = mlinksalesSrl
            End If
            !Code = mPartycode
            !Docdate = txtDocDate.mDocDate
            !Code = mPartycode
            !CurrName = LblCurrName.Caption
            !CurrRate = Val(LblCurrRate.Caption)
            !Docdate = txtDocDate.mDocDate
            mAmt = 0
            For i = 1 To Grid.Rows - 1
                mAmt = mAmt + Val(Grid.TextMatrix(i, 18))
            Next
            !Amt = Round(Val(LblAmt.Caption), 0)
            !Amt1 = Round(Val(mAmt), 0)
            !Val1 = Round(Val(mAmt), 0)
                    On Error Resume Next
        OpenRsView mData, "Orders", "Branch = '" + gBranch + "' And Yearcode+Type+prefix = '" + Left(Grid.TextMatrix(1, 9), 22) + "' And Srl = '" + Right(Grid.TextMatrix(1, 9), 6) + "' ", "", "*"
        If mData.EOF <> True Then
            !Amt2 = mData!Amt2
'            !Amt3 = mData!Amt3
'            !Amt4 = mData!Amt4
'            !Amt5 = mData!Amt5
'            !Amt6 = mData!Amt6
'            !Amt7 = mData!Amt7
            !Amt8 = mData!Amt8
'            !Amt9 = mData!Amt9
'            !Amt10 = mData!Amt10
'            !Amt11 = mData!Amt11
'            !Amt12 = mData!Amt12
'            !Amt13 = mData!Amt13
'            !Amt14 = mData!Amt14
'            !Amt15 = mData!Amt15
'            !Amt16 = mData!Amt16
'            !Amt17 = mData!Amt17
'            !Amt18 = mData!Amt18
'            !Amt19 = mData!Amt19
'            !Amt20 = mData!Amt20
'            !Amt21 = mData!Amt21
'            !Amt22 = mData!Amt22
'            !Amt23 = mData!Amt23
'            !Amt24 = mData!Amt24
'            !Amt25 = mData!Amt25
'            !Amt26 = mData!Amt26
'            !Amt27 = mData!Amt27
'
'
            !Val2 = mData!Val2
'            !Val3 = mData!Val3
'            !Val4 = mData!Val4
'            !Val5 = mData!Val5
'            !Val6 = mData!Val6
'            !Val7 = mData!Val7
            !Val8 = mData!Val8
'            !Val9 = mData!Val9
'            !Val10 = mData!Val0
'            !Val11 = mData!Val1
'            !val12 = mData!val12
'            !val13 = mData!val13
'            !val14 = mData!val14
'            !val15 = mData!val15
'            !val16 = mData!val16
'            !val17 = mData!val17
'            !val18 = mData!val18
'            !val19 = mData!val19
'            !val20 = mData!val20
'            !val21 = mData!val21
'            !val22 = mData!val22
'            !val23 = mData!val23
'            !val24 = mData!val24
'            !val25 = mData!val25
'            !val26 = mData!val26
'            !val27 = mData!val27

        End If
        mData.Close

           ' !TaxAmt = mTaxAmt
           ' !taxcode = mTaxCode
            !Qty = Val(Val(txtchlnqty.text) * -1)
            !taxable = mAmt
            !SGSTAmt = Round(Val(LblSGSTamt.Caption), 2)
            !CGSTAmt = Round(Val(LblCGSTAmt.Caption), 2)
            !IGSTAmt = Round(Val(LblIGSTAmt.Caption), 2)
            !Branch = gBranch
            !SalesMan = mSalesMan
            !Chlndate = txtDocDate.mDocDate
            !TouchValue = mTouchValue
            !DelyCode = mPartycode
            !AmtType = "0"
            !BrAmtType = "FOB"
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial2
            !Party = mPartycode
            !Qty2 = mqty2 * -1
            !Authorise = "A00"
            !Authids = gUser
            !EnteredBy = gUser
            !AltAddress = mAltAddnew
            !DelyAltAdd = mDelyAltaddnew
            .Update
        End With
        rssales.Close
        
        mSno = ""
        i = 1
        'Stock Table Append
        'Dim mFirstSno As Boolean, mAlloc As String, mArr() As String
        OpenRsAdd rssales, "Stock", ""
        With rssales
            For i = 1 To Grid.Rows - 1
                If Val(Grid.TextMatrix(i, 4)) <> 0 And Grid.TextMatrix(i, 2) <> "" Then
                    'mSno = FindSno(Trim(Str(Val(mSno) + 1)))
                    mSno = GetSnoIncrease(mSno, 5)
                    .AddNew
                    NullValueChange rssales
                    !YearCode = gYearcode
                    !MainType = "SL"
                    !SubType = mSalesSubType
                    !Type = mSalestype
                    !Prefix = mprefix
                    If UCase(gEntrymode) = "ADD" Then
                    !srl = mSalessrl
                    Else
                    !srl = mlinksalesSrl
                    End If
                    !Code = Grid.TextMatrix(i, 2)
                    !Sno = mSno
                    !Docdate = txtDocDate.mDocDate
                    !Party = mPartycode
                    If mFirstSno = False Then
                        !FirstSNo = 1
                        mFirstSno = True
                    Else
                        !FirstSNo = 0
                    End If
                    'add by ritesh on 14-Jul-2011
                    !wt = Val(Grid.TextMatrix(i, 5))
                    !CurrName = LblCurrName.Caption
                    !CurrRate = Val(Grid.TextMatrix(i, 22))
                    !Docdate = txtDocDate.mDocDate
                    !Qty = Val(Grid.TextMatrix(i, 4) * -1)
                    !Qty2 = Val(Grid.TextMatrix(i, 6) * -1)
                    !zQty = !Qty * -1
                    !Disc = Val(Grid.TextMatrix(i, 13))
                    !DiscAmt = Val(Grid.TextMatrix(i, 12))
                    If CmbExcise.text <> "None" Then
                        !exciseas = 2
                    Else
                        !exciseas = 0
                    End If
                    !Store = mStore
                    !OrdNumber = Grid.TextMatrix(i, 9)
                    '!Notinstock = 0
                    
                    If FindValue("Select isnull(ItemType,'') From Itemmaster Where Code='" + !Code + "'") = "I" Then
                            !Notinstock = 0
                    Else
                            !Notinstock = 1
                    End If
                
                    
                    '!TaxAmt = Round(mamt * mPct / 100, 2)
                    '!taxcode = Grid.TextMatrix(i, 15)
                    !taxable = Val(Grid.TextMatrix(i, 18))
                    !Branch = gBranch
                    !SalesMan = mSalesMan
                    !rateper = 1
                    !MRP = 0
                    !Batch = ""
                    !ExpDate = txtDocDate.mDocDate
                    !mfgdate = txtDocDate.mDocDate
                    !Chlndate = txtDocDate.mDocDate
                    !OrdDate = txtDocDate.mDocDate
                    !Pending = Val(Grid.TextMatrix(i, 4)) * -1
                    !InvoiceQty = Val(Grid.TextMatrix(i, 4))
                    !NewRateEntry = Val(Grid.TextMatrix(i, 10))
                    !CRate = Val(Grid.TextMatrix(i, 11))
                    !factor = Grid.TextMatrix(i, 7)
                   ' !unitrate = Val(Grid.TextMatrix(i, 3))
                    '!ZQty1 = Trim(Str(!Qty))
                    !ZQty1 = Val(Grid.TextMatrix(i, 4) * -1)
                    !QCDone = 1
                    !Authorise = "A00"
                    !PerUnit = Grid.TextMatrix(i, 14)
                    !unit = Grid.TextMatrix(i, 16)
                    !Unit2 = Grid.TextMatrix(i, 17)
                    !TouchValue = mTouchValue
                    '!DelyCode = mPartyCode
                    '!BrAmtType = "FOB"
                    !HWserial = gHWSerial
                    !HWserial2 = gHWSerial2
                    !Narr = Grid.TextMatrix(i, 10)
                    !QtyExc = !Qty * -1
                    !zQty = Round(!Qty, 2) * -1
                    If UCase(!CurrName) <> "INR" Then
                        !unitRate = Val(Grid.TextMatrix(i, 8))
                        !Rate = Val(!CRate) * Val(!CurrRate)
                        !NewRate = !Rate
                    Else
                        !unitRate = Val(Grid.TextMatrix(i, 8))
                        !Rate = Val(Grid.TextMatrix(i, 11))
                        !NewRate = Val(Grid.TextMatrix(i, 11))
                    End If
                    
                    If gCompany = "SURAJ" Then
                        !WoNumber = Grid.TextMatrix(i, 21)
                        !OrdNumber = Grid.TextMatrix(i, 9)
                    End If
                    'If Grid.Cols = 21 Or Grid.Cols = 23 Or Grid.Cols = 25 Then
                        mAlloc = Grid.TextMatrix(i, 20)
                        If mAlloc <> "" Then
                            mArr = Split(mAlloc, "^")
                            For n = 0 To UBound(mArr())
                                If InStr(mArr(n), "~") <> 0 Then
                                    rssales.Fields(Mid(mArr(n), 1, InStr(mArr(n), "~") - 1)).Value = Mid(mArr(n), InStr(mArr(n), "~") + 1)
                                End If
                            Next
                        End If
                    'End If
                    !AgreementNumber = gYearcode + gType + mprefix + mSno + msrl
                    !chlnnumber = ""
                    !SGSTAmt = Val(Grid.TextMatrix(i, 27))
                    !HSNCode = Grid.TextMatrix(i, 25)
                    !SGSTRate = Val(Grid.TextMatrix(i, 26))
                    !CGSTAmt = Val(Grid.TextMatrix(i, 29))
                    !CGSTRate = Val(Grid.TextMatrix(i, 28))
                    !IGSTrate = Val(Grid.TextMatrix(i, 30))
                    !IGSTAmt = Val(Grid.TextMatrix(i, 31))
                    !Amt = Val(Grid.TextMatrix(i, 32))
                    .Update
                End If
            Next
            .Close
        End With
        
        If UCase(gEntrymode) = "ADD" Then
            msrl = mSalessrl
        Else
            msrl = mlinksalesSrl
        End If
    
        FrmAddon.SaveData gYearcode, "SL", mSalesSubType, mSalestype, mprefix, mSalessrl, GetTouchValue, MMddYY(txtDocDate.mDate)
        
        If CmbExcise.text <> "None" Then
        'Dim rsExcise As New ADODB.Recordset
            OpenRsAdd rsExcise, "StockExcise", ""
            With rsExcise
                For i = 1 To Grid.Rows - 1
                    If Val(Grid.TextMatrix(i, 4)) <> 0 And Grid.TextMatrix(i, 2) <> "" Then
                        .AddNew
                        NullValueChange rsExcise
                        .Fields("YearCode") = gYearcode
                        .Fields("Branch") = gBranch
                        .Fields("Type") = mSalestype
                        .Fields("SubType") = mSalesSubType
                        .Fields("Prefix") = mprefix
                        If gEntrymode = "Add" Then
                            .Fields("Srl") = mSalessrl
                        Else
                            .Fields("Srl") = mlinksalesSrl
                        End If
                        .Fields("Sno") = Grid.TextMatrix(i, 1)
                        .Fields("Code") = Grid.TextMatrix(i, 2)
                        .Fields("Qty") = Val(Grid.TextMatrix(i, 4) * -1)
                        If mFirstSno = False Then
                            !FirstSNo = 1
                            mFirstSno = True
                        Else
                            !FirstSNo = 0
                        End If
                        'Dim xexciseas As String
                        xexciseas = 2
                        .Fields("ExciseAs") = 2
                        .Fields("MainType") = "SL"
                        .Fields("DocDate") = txtDocDate.mDocDate
                        .Fields("Excise000100000") = 0
                        .Fields("Excise000009987") = 0
                        .Fields("Excise000009995") = 0
                        .Fields("Excise000009999") = 0
                        .Fields("IsNotExcise") = 0
                        'Dim mtariff As String
                        mtariff = FindValue("select tariff from itemmaster where code='" + Grid.TextMatrix(i, 2) + "'")
                        .Fields("Tariff") = IIf(mtariff <> "", mtariff, "")
                        .Fields("TouchValue") = mTouchValue
                        .Fields("Authorise") = "A00"
                        .Fields("Qty2") = !Qty2 = Val(Grid.TextMatrix(i, 6) * -1)
                        .Fields("Unit2") = "KGS"
                        .Fields("Unit") = "KGS"
                        .Fields("Rate") = !Rate = Val(Grid.TextMatrix(i, 10))
                        .Fields("HWSerial") = gHWSerial
                        .Fields("ExcDate") = txtDocDate.mDocDate
                        .Fields("TotQty") = Val(txtchlnqty.text)
                        .Fields("ExcUnits") = ""
                        .Fields("RateType") = 0
                        .Fields("AmoRate") = 0
                        .Fields("cRate") = 0
                        .Fields("Excise000009986") = 0
                        .Fields("Excise000100006") = 0
                        .Fields("MRPRate") = 0
                        .Fields("AbtRate") = 0
                        .Fields("AssRateOrg") = 0
                        .Fields("QtyEqsn") = ""
                        .Fields("Excise000009985") = 0
                        .Fields("Excise000100007") = 0
                        .Fields("HWSERIAL2") = gHWSerial2
                        .Fields("Excise000009983") = 0
                        .Fields("Excise000009984") = 0
                        .Fields("ADC") = 0
                        .Fields("ADCAmt") = 0
                        .Fields("Excise000100010") = 0
                        .Fields("TotADC") = 0
                        .Fields("TotADCAmt") = 0
                        .Fields("Excise000009988") = 0
                        .Fields("Excise000009971") = 0
                        .Fields("Excise000009972") = 0
                        .Fields("Excise000009973") = 0
                        .Fields("Excise000009974") = 0
                        .Fields("Excise000009975") = 0
                        .Fields("Excise000009978") = 0
                        .Fields("Excise000009979") = 0
                        .Fields("Excise000100011") = 0
                        .Fields("AssAmt") = Val(LblAmt.Caption) * Val(LblCurrRate.Caption)
                        
                        
                        .Fields("ExcRate") = Val(12.5)
                        .Fields("TotExcRate") = Val(12.5)
                        .Fields("AssRate") = Val(12.5)
                        
                        .Fields("ExcAmt") = Val((Val(LblAmt.Caption) * Val(Grid.TextMatrix(i, 22))) * Val(.Fields("ExcRate"))) / 100
                        
                        .Fields("TotCess") = 0
                        .Fields("Cess") = 0
                         If Val(.Fields("cess")) <> 0 Then
                            .Fields("CessAmt") = Val((Val(LblAmt.Caption) * Val(Grid.TextMatrix(i, 22))) * Val(.Fields("Cess"))) / 100
                         End If
                        .Fields("TotSheCess") = 0
                        .Fields("SheCess") = 0
                        
                        If Val(.Fields("Shecess")) <> 0 Then
                            .Fields("SheCessAmt") = Val((Val(LblAmt.Caption) * Val(Grid.TextMatrix(i, 22))) * Val(.Fields("Shecess"))) / 100
                        End If
                        .Update
                    End If
                Next
            .Close
            End With
        End If
        
            
        If UCase(gEntrymode) = "ADD" And gCompany = "SURAJ" Then
            OpenRsChange mUpdate, "Stockexcise", "Branch = '" + gBranch + "' And YearCode = '" + gYearcode + "' And Type = '" + mSalestype + "'  And Srl = '" + mSalessrl + "' Group By Branch,YearCode,Type,Srl ", "", "Sum(Abs(ExcAmt)) as TotExcAmt,Sum(SheCessAmt) as TotSheCessAmt,Sum(AssAmt) as TotAssAmt,Sum(cessAmt) as TotCessAmt"
        Else
            OpenRsChange mUpdate, "StockExcise", "Branch = '" + gBranch + "' And YearCode = '" + gYearcode + "' And Type = '" + mSalestype + "'  And Srl = '" + mlinksalesSrl + "' Group By Branch,YearCode,Type,Srl ", "", "Sum(Abs(ExcAmt)) as TotExcAmt,Sum(SheCessAmt) as TotSheCessAmt,Sum(AssAmt) as TotAssAmt,Sum(cessAmt) as TotCessAmt"
        End If
        If mUpdate.EOF = False Then
        mUpdate.MoveFirst
            Do While mUpdate.EOF <> True
                'Dim Oqty As String
                CnnDatabase.Execute "Update StockExcise Set TotExcAmt= " & mUpdate!TotExcAmt & ",TotAssAmt= " & mUpdate!TotAssAmt & ",TotCessAmt= " & mUpdate!TotCessAmt & ",TotSheCessAmt= " & mUpdate!TotSHECessAmt & " Where Branch = '" + gBranch + "' And YearCode = '" + gYearcode + "' And Type = '" + mSalestype + "'  And Srl = '" + mSalessrl + "' "
                mUpdate.MoveNext
            Loop
        End If
        mUpdate.Close
        If gCompany = "SURAJ" Then
            FrmItemAddon.SaveData gYearcode, "SL", mSalesSubType, mSalestype, mprefix, mSalessrl, GetTouchValue, MMddYY(txtDocDate.mDocDate)
        Else
        End If
        mYearCode = gYearcode
        PostSaveQuery mYearCode, gBranch, gType, mprefix, txtsrl
End If
            If UCase(gEntrymode) = "ADD" And gCompany = "SURAJ" Then
        OpenRsChange mUpdate, "Stock", "Branch = '" + gBranch + "' And Yearcode ='" + gYearcode + "' And Type = '" + gType + "' And Prefix = '" + mprefix + "' And Srl ='" + msrl + "' And OrdNumber in (" + txtWOOrderNo.text + ") Group By OrdNumber ", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
    Else
        OpenRsChange mUpdate, "Stock", "Branch = '" + gBranch + "' And  subtype in ('RS','XS') And OrdNumber in (" + txtWOOrderNo.text + ") Group By OrdNumber  ", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
    End If
    If mUpdate.EOF = False Then
    mUpdate.MoveFirst
        Do While mUpdate.EOF <> True
            Dim Oqty As String
            Oqty = Val(mUpdate!Qty)
            If UCase(gEntrymode) = "ADD" Then
                CnnDatabase.Execute "Update OrdersStk Set Pending= Pending - " + Oqty + " Where Branch = '" + gBranch + "' And Yearcode+Type+Prefix+Sno+srl = '" + mUpdate!OrdNumber + "'"
            Else
                CnnDatabase.Execute "Update OrdersStk Set Pending= Qty - " + Oqty + " Where Branch = '" + gBranch + "' And Yearcode+Type+Prefix+Sno+srl = '" + mUpdate!OrdNumber + "'"
            End If
            mUpdate.MoveNext
        Loop
    End If
    mUpdate.Close
    
            
            Dim mw As String
            If UCase(gEntrymode) = "ADD" Then
                If txtWonumber.text <> "" Then
                        mw = txtWonumber.text
                        If mw <> "" Then
                            mArr = Split(mw, ",")
                            For n = 0 To UBound(mArr())
                                'If InStr(mArr(n), "~") <> 0 Then
                                    OpenRsAdd rssales, "PlanningCopyRef", ""
                                    With rssales
                                        .AddNew
                                        NullValueChange rssales
                                        !PlanningcopyNo = Replace(Mid(mArr(n), InStr(mArr(n), "~") + 1), "'", "")
                                        !Chlnno = txtsrl.text
                                        !ChlnBranch = gBranch
                                        !Chlndate = txtDocDate.mDate
                                        !Chlntype = mtype
                                        Dim abc As New ADODB.Recordset
                                        abc.Open "Select * From YieldSheet Where Branch ='" + gBranch + "' And PLanningcopyNo = '" + !PlanningcopyNo + "' And Yearcode = '" + gYearcode + "'", CnnDatabase, adOpenStatic, adLockReadOnly
                                        If abc.EOF <> True Then
                                            !YieldSheetYearcode = abc!YearCode
                                            !YieldSheetNo = abc!srl
                                            !FinishKgs = abc!FinishKgs
                                            !Finishnos = abc!Finishnos
                                            !Rmkgs = abc!Rmkgs
                                            !Rmnos = abc!Rmnos
                                            !Scrap = abc!Scrap
                                            !RL = abc!RL
                                            !Wastage = abc!Wastage
                                            !Rejected = abc!Rejected
                                            !Loss = abc!Loss
                                            !peelingscrap = abc!peelingscrap
                                        End If
                                        abc.Close
                                        .Update
                                        .Close
                                    End With
                                 'End If
                            Next
                        End If
                End If
            End If
    
    
    Grid.Rows = 1
    Grid.Rows = 2
    Grid.FixedRows = 1
    TxtOrdNumber.text = ""
    cmbParty.Enabled = True

    If UCase(gEntrymode) = "ADD" Then
        TextBoxBlank Me
    Else
        Unload Me
        Unload frmmain
    End If
    
End Function

Private Sub Form_Activate()
    formcenter Me
End Sub
Private Sub Form_Load()
    mTempItemAddon = TempFileCreate("Addon@D", "")
    FrmItemAddon.mtempaddon = mTempItemAddon
    FrmItemAddon.msubtype = gSubtype
    FrmItemAddon.mtype = gType
    FrmAddon.msubtype = gSubtype
    FrmAddon.mtype = gType
    FrmAddon.SetData
    
    
    Entrymode = "Add"
    
    Call comboboxaddfromdata(cmbParty, "Select Name from Master Where flag='L' and BaseGr in ('D','U') order by name", "")
    Call comboboxaddfromdata(CmbType, "Select Code+' '+ Name from Doctypes Where Subtype='OC' And Code = '" + gType + "' and Branch='" + gBranch + "' and left(Code,1)<>'%'", "")
    
    Dim mSType As String
    mSType = GetSalesType(gType)
    
    If mSType <> "" Then Call comboboxaddfromdata(CmbSales, "Select Code+' '+ Name from Doctypes Where Branch='" + gBranch + "' and Code in (" + mSType + ")", "")
    
    If FindValue("Select isnull(name,'') From sysobjects where name = 'PlanningCopyRef'") = "" Then
        CnnDatabase.Execute "Create Table PlanningCopyref  (PlanningCopyNo text,ChlnNo varchar(50),ChlnDate datetime,ChlnBranch varchar(6),ChlnSno varchar(5))"
    End If
    
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='YieldSheetNo'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add YieldSheetNo Varchar(254)"
           CnnDatabase.Execute "Update PlanningCopyref Set YieldSheetNo = '' "
    End If
    
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='Chlntype'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add Chlntype Varchar(254)"
           CnnDatabase.Execute "Update PlanningCopyref Set Chlntype = '' "
    End If
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='YieldSheetYearcode'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add YieldSheetYearcode Varchar(254)"
           CnnDatabase.Execute "Update PlanningCopyref Set YieldSheetYearcode = '' "
    End If
    
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='FinishKgs'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add FinishKgs Money"
           CnnDatabase.Execute "Update PlanningCopyref Set FinishKgs = 0 "
    End If
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='FinishNos'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add FinishNos Money"
           CnnDatabase.Execute "Update PlanningCopyref Set FinishNos = 0 "
    End If
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='RMKgs'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add RMKgs Money"
           CnnDatabase.Execute "Update PlanningCopyref Set RMKgs = 0 "
    End If
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='RMNos'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add RMNOs Money"
           CnnDatabase.Execute "Update PlanningCopyref Set RMNOs = 0 "
    End If
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='scrap'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add Scrap Money"
           CnnDatabase.Execute "Update PlanningCopyref Set Scrap = 0 "
    End If
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='RL'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add RL Money"
           CnnDatabase.Execute "Update PlanningCopyref Set RL = 0 "
    End If
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='Wastage'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add Wastage Money"
           CnnDatabase.Execute "Update PlanningCopyref Set Wastage = 0 "
    End If
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='Rejected'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add Rejected Money"
           CnnDatabase.Execute "Update PlanningCopyref Set Rejected = 0 "
    End If
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='LOSS'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add LOSS Money"
           CnnDatabase.Execute "Update PlanningCopyref Set LOSS = 0 "
    End If
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'PlanningCopyref'  And COLUMN_NAME ='PeelingScrap'") = "" Then
           CnnDatabase.Execute "Alter Table PlanningCopyref Add PeelingScrap Money"
           CnnDatabase.Execute "Update PlanningCopyref Set PeelingScrap = 0 "
    End If
    CmbType.Enabled = False
    txtboxtextblank Me
    txtDocDate.getdate Date
    gridsetting
    mprefix = "        "
    If CmbType.ListCount > 0 Then CmbType.ListIndex = 0
    If UCase(gEntrymode) <> "ADD" Then GetDataEdit
    If gCompany = "SURAJ" Then FrameWorkOrder.Visible = True
End Sub

Private Sub Grid_DblClick()
   On Error Resume Next
   mRow = Grid.RowSel
   mCol = Grid.ColSel
    If mCol = 6 Then
        With Grid
            .Row = mRow: .Col = mCol
            txtValue.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
            txtValue.text = .TextMatrix(mRow, mCol)
            txtValue.Visible = True
            txtValue.SetFocus
        End With
    End If
End Sub

Private Sub txtbatch_Lostfocus()
    Dim mBatch As String, mSno As String
    Dim mBatchQty As Currency
    Dim mBatchQty2 As Currency
    If txtbatch.text <> "" Then
        mBatch = Mid(Trim(txtbatch.text), 2, Len(Trim(txtbatch.text)))
        Dim rsBatch As New ADODB.Recordset
        mBatchQty = Val(FindValue("select sum(qty) from stock where Batch='" + mBatch + "' and Store='" + mStore + "' And NotInStock=0 and WoNumber = '" + mWONumber + "'"))
        mBatchQty2 = Val(FindValue("select sum(qty2) from stock where Batch='" + mBatch + "' and Store='" + mStore + "' And NotInStock=0 and WoNumber = '" + mWONumber + "'"))
    If mBatchQty > 0 Then
        For i = 0 To Grid.Rows - 1
            If Grid.TextMatrix(i, 2) = mBatch Then
                MsgBox "Dear " + gUser + ", This batch already selected in this challan", vbOKOnly + vbInformation
                Exit Sub
            End If
        Next
        
        'OpenRsView rsBatch, "", "", "select Batch,ExpDate,MfgDate from stock where code='" + mItemCode + "' and Batch='" + mBatch + "' and Qty>0 and Store='" + mStore + "'"
        OpenRsView rsBatch, "", "", "select Batch,ExpDate,MfgDate,Wonumber from stock where Batch='" + mBatch + "' and Qty>0 and Store='" + mStore + "'"
        If rsBatch.EOF = False Then
            With Grid
                .Rows = .Rows + 1
                mRow = .Rows - 2
                mSno = FindSno(mRow - 1)
                .TextMatrix(mRow, 1) = mSno
                .TextMatrix(mRow, 2) = mBatch
                .TextMatrix(mRow, 3) = mBatchQty
                .TextMatrix(mRow, 4) = mBatchQty2
                .TextMatrix(mRow, 5) = rsBatch!ExpDate
                .TextMatrix(mRow, 6) = rsBatch!mfgdate
                Dim mOA As String
                mOA = FindValue("Select Distinct WoParent From WorkOrder Where Yearcode+Type+SNO+srl = '" + rsBatch!WoNumber + "'")
                .TextMatrix(mRow, 9) = mOA
            End With
        End If
        rsBatch.Close
    End If
    End If
    txtbatch.text = ""
    QtyCalc
End Sub
Private Sub TxtBatch_DblClick()
    With frmpickdata
         txtbatch.text = ""
        .Tag = "Batch"
        '.mRepStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate as Qty from Stock where Code='" + mItemCode + "' And NotinStock=0 and Store='" + mStore + "' And WONumber in (" + mWONumber + ") Group By Batch,ExpDate,MfgDate Having(Sum(Qty))>0 Order by Batch"
        .mRepStr = "Select Batch,Sum(Qty) as Qty,Sum(Qty2) as Qty2 from Stock where NotinStock=0 and Store='" + mStore + "' And WONumber in (" + mWONumber + ") ANd Batch not in (Select Distinct Batch From Stock Where SubType ='OC' and Batch <>'') Group By Batch  Having(Sum(Qty))<>0 Order by Batch"
        .mMultiSelect = True
        frmpickdata.cmdSelectAll.Visible = True
        .Show vbModal
        If .Tag <> "" Then
            Dim rsBatch As New ADODB.Recordset
            Dim mSno As String
            'OpenRsView rsBatch, "", "", "Select Code,batch,sum(qty) as Qty,Sum(Qty2) as Qty2, MfgDate,ExpDate,Sum(wt) as wt From Stock where code='" + mItemCode + "' and Store='" + mStore + "' and Batch in (" + .Tag + ")  and notinstock = 0 and Left(Authorise,1) = 'A' Group By Batch,ExpDate,MfgDate,code Order By Batch"
            OpenRsView rsBatch, "", "", "Select Code,batch,sum(qty) as Qty,Sum(Qty2) as Qty2,Sum(wt) as wt From Stock where Store='" + mStore + "' and Batch in (" + .Tag + ")  and notinstock = 0 and Left(Authorise,1) = 'A' Group By Batch,code Having Sum(Qty) <>0 Order By Batch"
            If rsBatch.EOF = False Then
                rsBatch.MoveFirst
                'modified by ritesh on 14-Jul-2011
                If Grid.Rows = 2 Then
                    Grid.Rows = 1
                Else
                    Grid.Rows = Grid.Rows - 1
                End If
                Dim mWO As String, mOA As String
                rsBatch.MoveFirst
                Do While rsBatch.EOF = False
                    Grid.Rows = Grid.Rows + 1
                    mRow = Grid.Rows - 1
                    mSno = FindSno(mRow - 1)
                    Grid.TextMatrix(mRow, 1) = mSno
                    Grid.TextMatrix(mRow, 2) = rsBatch!Code
                    Grid.TextMatrix(mRow, 3) = rsBatch!Batch
                    Grid.TextMatrix(mRow, 4) = rsBatch!Qty
                    'modified by ritesh on 14-Jul-2011
                    Grid.TextMatrix(mRow, 5) = rsBatch!wt
                    Grid.TextMatrix(mRow, 6) = rsBatch!Qty2
                 Dim mExpDate As Date, mMfgDate As Date, mUnit As String, mUnit2 As String
                    
                    mExpDate = FindValue("Select Top 1 ExpDate From Stock Where Batch = '" + rsBatch!Batch + "' and Store = '" + mStore + "' and Wonumber<>'' Order By ExpDate Desc")
                    mMfgDate = FindValue("Select Top 1 ExpDate From Stock Where Batch = '" + rsBatch!Batch + "' and Store = '" + mStore + "' and Wonumber<>'' Order By ExpDate Desc")
                    Grid.TextMatrix(mRow, 7) = mExpDate
                    Grid.TextMatrix(mRow, 8) = mMfgDate
                    mWO = FindValue("Select Distinct Wonumber From Stock Where Batch = '" + rsBatch!Batch + "' and Store = '" + mStore + "' and Wonumber<>''")
                    mOA = FindValue("Select Distinct WoParent From WorkOrder Where Yearcode+Type+Prefix+srl = '" + mWO + "' and WoParent<>''")
                    Grid.TextMatrix(mRow, 9) = mOA
                    mRate = FindValue("Select IsNull(Rate,0) From Ordersstk Where Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mPerUnit = FindValue("Select PerUnit From Ordersstk Where Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mDiscPer = FindValue("Select IsNull(Disc,0) From Ordersstk Where Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mTaxCode = FindValue("Select TaxCode From Ordersstk Where Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mDiscAmt = FindValue("Select IsNull(DiscAmt,0) From Ordersstk Where Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mSalesMan = FindValue("Select SalesMan From Orders Where Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) And Prefix = substring('" + mOA + "',15,8) And Srl = Right('" + mOA + "',6)")
                    mUnit = FindValue("Select Unit From Ordersstk Where Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mUnit2 = FindValue("Select Unit2 From Ordersstk Where Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    Grid.TextMatrix(mRow, 10) = ""
                    Grid.TextMatrix(mRow, 11) = mRate
                    Grid.TextMatrix(mRow, 12) = mDiscAmt
                    Grid.TextMatrix(mRow, 13) = mDiscPer
                    Grid.TextMatrix(mRow, 14) = mPerUnit
                    Grid.TextMatrix(mRow, 15) = mTaxCode
                    Grid.TextMatrix(mRow, 16) = mUnit
                    Grid.TextMatrix(mRow, 17) = mUnit2
                    rsBatch.MoveNext
                Loop
            End If
            rsBatch.Close
        End If
    End With
    Unload frmpickdata
    Grid.Rows = Grid.Rows + 1
    Grid.FixedRows = 1
    QtyCalc
    Grid.SetFocus
End Sub
Private Function DefVarType()
    Dim rstrtype As New ADODB.Recordset
    OpenRsView rstrtype, "DocTypes", " code+' '+name='" + CmbType.text + "' And Branch='" + gBranch + "'", ""
    If rstrtype.EOF = False Then
        mStore = rstrtype!DefaultStore
    End If
    rstrtype.Close
End Function
Private Function gridsetting()
    With Grid
        .Rows = 2
        .Cols = 33
        .TextMatrix(0, 1) = "Sno."
        .TextMatrix(0, 2) = "Code"
        .TextMatrix(0, 3) = "Batch No."
        .TextMatrix(0, 4) = "Qty."
        .TextMatrix(0, 5) = "Wt"
        .TextMatrix(0, 6) = "Qty2"
        .TextMatrix(0, 7) = "Factor"
        .TextMatrix(0, 8) = "Unit Rate"
        .TextMatrix(0, 9) = "OrdNumber"
        .TextMatrix(0, 10) = "Narr"
        .TextMatrix(0, 11) = "Rate"
        .TextMatrix(0, 12) = "DiscAmt"
        .TextMatrix(0, 13) = "Disc"
        .TextMatrix(0, 14) = "PerUnit"
        .TextMatrix(0, 15) = "TaxCode"
        .TextMatrix(0, 16) = "Unit"
        .TextMatrix(0, 17) = "Unit2"
        .TextMatrix(0, 18) = "Net Amt"
        .TextMatrix(0, 20) = "Allocation"
        .TextMatrix(0, 21) = "Workorder No."
        .TextMatrix(0, 22) = "Curr Rate"
        .TextMatrix(0, 25) = "HSN Code"
        .TextMatrix(0, 26) = "SGST Rate"
        .TextMatrix(0, 27) = "SGST Amt"
        .TextMatrix(0, 28) = "CGST Rate"
        .TextMatrix(0, 29) = "CGST Amt"
        .TextMatrix(0, 30) = "IGST Rate"
        .TextMatrix(0, 31) = "IGST Amt"
        .TextMatrix(0, 32) = "Amt"
        .ColWidth(0) = 0
        .ColWidth(1) = 800
        .ColWidth(2) = 1000
        .ColWidth(3) = 1500
        .ColWidth(4) = 1000
        .ColWidth(5) = 450
        .ColWidth(6) = 1000
        .ColWidth(7) = 1500
        .ColWidth(8) = 1500
        .ColWidth(9) = 4000
        .ColWidth(10) = 4000
        .ColWidth(16) = 0
        .ColWidth(17) = 0
        .ColWidth(18) = 1500
        .ColWidth(19) = 0
        .ColWidth(20) = 2000
        
        .FixedRows = 1
    End With
End Function
Private Function QtyCalc()
    mQty = 0
    mqty2 = 0
    mValue = 0
    For i = 1 To Grid.Rows - 1
        If UCase(LblCurrName.Caption) <> "INR" Then
            If UCase(Grid.TextMatrix(i, 14)) <> UCase(Grid.TextMatrix(i, 17)) Then
                Grid.TextMatrix(i, 18) = (Val(Grid.TextMatrix(i, 4))) * Val(Val(Grid.TextMatrix(i, 8)))
            Else
                Grid.TextMatrix(mRow, 18) = (Val(Grid.TextMatrix(i, 6))) * Val(Val(Grid.TextMatrix(i, 8)))
            End If
        Else
            If Grid.TextMatrix(i, 14) <> Grid.TextMatrix(i, 17) Then
                Grid.TextMatrix(i, 18) = (Val(Grid.TextMatrix(i, 4))) * Val(Val(Grid.TextMatrix(i, 8)))
            Else
                Grid.TextMatrix(i, 18) = (Val(Grid.TextMatrix(i, 6))) * Val(Val(Grid.TextMatrix(i, 8)))
            End If
        End If
                
                            
                            Grid.TextMatrix(mRow, 27) = Round(Val(Grid.TextMatrix(i, 18)) * Val(Grid.TextMatrix(mRow, 26)) / 100, 2)
                           ' Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                            Grid.TextMatrix(mRow, 29) = Round(Val(Grid.TextMatrix(i, 18)) * Val(Grid.TextMatrix(mRow, 28)) / 100, 2)
                            'Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                            Grid.TextMatrix(mRow, 31) = Round(Val(Grid.TextMatrix(i, 18)) * Val(Grid.TextMatrix(mRow, 30)) / 100, 2)
                            Grid.TextMatrix(mRow, 32) = Val(Grid.TextMatrix(i, 18)) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                       
        
        mQty = mQty + Val(Grid.TextMatrix(i, 4))
        mqty2 = mqty2 + Val(Grid.TextMatrix(i, 6))
        mInvIGstAmt = mInvIGstAmt + Val(Grid.TextMatrix(i, 31))
        mInvCGstAmt = mInvCGstAmt + Val(Grid.TextMatrix(i, 29))
        mInvSGstAmt = mInvSGstAmt + Val(Grid.TextMatrix(i, 27))
        mValue = mValue + Val(Grid.TextMatrix(i, 32))
    Next
    txtchlnqty.text = mQty
    txtChlnQty2.text = mqty2
    LblAmt.Caption = Round(mValue, 2)
    LblCGSTAmt.Caption = Round(mInvCGstAmt)
    LblSGSTamt.Caption = Round(mInvSGstAmt)
    LblIGSTAmt.Caption = Round(mInvIGstAmt)
End Function
Private Sub TxtOrdNumber_DblClick()
    mPartycode = FindValue("select code from Master where name='" + cmbParty.text + "' and Flag='L'")
    For i = 0 To ListParty.ListCount - 1
        If ListParty.Selected(i) = True Then
            ListParty.ListIndex = i
            mCode = FindValue("Select Code From Master Where Name =  '" + ListParty.text + "'")
            mName = mName + mCode
        End If
    Next
    
    mName = mName + mPartycode
    
    If mName = "" Then Exit Sub
    cmbParty.Enabled = False
    With frmpickdata
        .mRepCode = "PICKDATA - ORDER"
        .mRepStr = " from OrdersStk as a" & _
            " inner join itemmaster on itemmaster.code=a.code" & _
            " where Charindex(a.Party,'" + mName + "')<>0 and a.subtype='OS' and a.Pending>0 " & _
            " order by a.docdate,a.type,a.srl"
        .lblheading.Caption = "Pick from Orders"
        .mMultiSelect = True
        .Tag = "SOrder"
        .Show vbModal
        If .Tag <> "" Then
    '        cmdSelectAll.Visible = True
            TxtOrdNumber.text = .Tag
            'OpenRsView rsFind, "OrdersStk", "YearCode='" + Left(TxtOrdNumber.text, 11) + "' And Type='" + Mid(TxtOrdNumber.text, 12, 3) + "' and Prefix='" + Mid(TxtOrdNumber.text, 15, 8) + "' And Sno='" + Mid(TxtOrdNumber.text, 23, 5) + "' And Srl='" + Right(TxtOrdNumber.text, 6) + "'"
            mOrdNumber = ""
            mOrdNumber = Mid(.Tag, 1, Len(.Tag))
            
            mWONumber = ""
            OpenRsView rsFind, "WorkOrder", "WOParent in (" + mOrdNumber + ")", , "WOParent,YearCode,Type,Prefix,Srl"
            If rsFind.EOF = False Then
                rsFind.MoveFirst
                Do While rsFind.EOF = False
                    mWONumber = mWONumber + "'" + rsFind!YearCode + rsFind!Type + rsFind!Prefix + rsFind!srl + "',"
                    rsFind.MoveNext
                Loop
                If mWONumber <> "" Then mWONumber = Mid(mWONumber, 1, Len(mWONumber) - 1)
            End If
            rsFind.Close
        End If
    End With
    Unload frmpickdata
End Sub
Private Sub TxtOrdNumber_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
Private Sub GetDataEdit()
    Dim rsData As New ADODB.Recordset
    OpenRsView rsData, "Stock", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "' order by Sno"
    If rsData.EOF = False Then
        Grid.Rows = 1
        rsData.MoveFirst
        mAltAddnew = FindValue("Select Altaddress From Sales Where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'")
        mDelyAltaddnew = FindValue("Select delyaltadd From Sales Where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'")
        
        ComboDataSelect CmbType, FindValue("select IsNull(Code+' '+Name,'') from DocTypes where Code='" + gType + "' and Branch='" + gBranch + "'")
        ComboDataSelect cmbParty, FindValue("Select IsNull(Name,'') from Master where Code='" + rsData!Party + "'")
        cmbParty.Enabled = False
        CmbType.Enabled = False
        txtsrl.text = rsData!srl
        txtDocDate.getdate rsData!Docdate
        mtype = rsData!Type
        mprefix = rsData!Prefix
        msrl = rsData!srl
        Dim mAgreementnumber As String, mL As String
        Do While rsData.EOF = False
            mAgreementnumber = rsData!YearCode + rsData!Type + rsData!Prefix + rsData!Sno + rsData!srl
            If mAgreementnumber <> "" Then mL = FindValue("Select Type From Stock Where Branch = '" + gBranch + "' and Agreementnumber = '" + mAgreementnumber + "' And Subtype in ('rs','xs')")
            If CmbSales.text = "" And mL <> "" Then ComboDataSelect CmbSales, FindValue("Select Code+' '+Name From Doctypes Where branch ='" + gBranch + "' And code='" + mL + "'")
            If InStr(txtWOOrderNo.text, rsData!OrdNumber) = 0 Then
                txtWOOrderNo.text = txtWOOrderNo.text + "'" + rsData!OrdNumber + ""
                txtWOOrderNo.text = txtWOOrderNo.text + "',"
            End If
            If InStr(txtWonumber.text, rsData!WoNumber) = 0 Then
                txtWonumber.text = txtWonumber.text + rsData!WoNumber + ","
            End If
            If Len(txtWOOrderNo.text) <= 34 Then
                txtWOOrderNo.text = Left(txtWOOrderNo.text, 33)
            End If
            If Len(txtWonumber.text) <= 37 Then
                txtWonumber.text = Left(txtWonumber.text, 36)
            End If
            txtWOOrderNo.Enabled = False
            txtWonumber.Enabled = False
            Grid.AddItem "" + vbTab _
                & CStr(Val(rsData!Sno)) + vbTab _
                & rsData!Code + vbTab _
                & rsData!Batch + vbTab _
                & CStr(Abs(rsData!Qty)) + vbTab _
                & CStr(rsData!wt) + vbTab _
                & CStr(Abs(rsData!Qty2)) + vbTab _
                & CStr(rsData!factor) + vbTab _
                & CStr(rsData!unitRate) + vbTab _
                & rsData!OrdNumber + vbTab _
                & rsData!Narr + vbTab _
                & CStr(IIf(rsData!CurrName <> "INR", rsData!CRate, rsData!Rate)) + vbTab _
                & CStr(rsData!DiscAmt) + vbTab _
                & CStr(rsData!Disc) + vbTab _
                & rsData!PerUnit + vbTab _
                & rsData!taxcode + vbTab _
                & rsData!unit + vbTab _
                & rsData!Unit2 + vbTab _
                & " " + vbTab _
                & CStr(rsData!WoNumber)
                
                Grid.TextMatrix(Grid.Rows - 1, 20) = ""
                For i = 0 To rsData.Fields.Count - 1
                    If Left(UCase(rsData.Fields(i).Name), 1) = "X" Then
                        Grid.TextMatrix(Grid.Rows - 1, 20) = Grid.TextMatrix(Grid.Rows - 1, 20) + rsData.Fields(i).Name + "~" + rsData.Fields(i).Value + "^"
                    End If
                Next

                Grid.TextMatrix(Grid.Rows - 1, 21) = rsData!WoNumber
                Grid.TextMatrix(Grid.Rows - 1, 22) = rsData!CurrRate
        rsData.MoveNext
        Loop
    End If
    rsData.Close
    
    If txtWOOrderNo.text <> "" Then
        txtWOOrderNo.text = Mid(txtWOOrderNo.text, 1, Len(txtWOOrderNo.text) - 1)
    End If
    
    CnnDatabase.Execute "Insert into " + mTempItemAddon + " Select * From Addon@D where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And Type='" + gType + "' And Prefix='" + gPrefix + "' And Srl='" + gSrl + "'"
    
    If UCase(gEntrymode) = "DELETE" Then
        cmdSave.Caption = "Delete"
        Grid.Enabled = False
    End If
    QtyCalc
    
    If mL <> "" Then
        cmdSave.Caption = "View"
        cmdSave.Enabled = False
        
        cmdprodadd.Enabled = False
        cmdProdDelete.Enabled = False
        cmdProdEdit.Enabled = False
        Grid.Enabled = False
    End If
    
End Sub
Private Sub DeleteTransaction()
    With CnnDatabase
        .BeginTrans
         '.Execute "Update OrdersStk set Pending=Qty-IsNull((Select sum(Qty) from Stock where OrdNumber='" + TxtOrdNumber.text + "'),0) " _
        '    & "where YearCode='" + Left(TxtOrdNumber.text, 11) + "' And Type='" + Mid(TxtOrdNumber.text, 12, 3) + "' and Prefix='" + Mid(TxtOrdNumber.text, 15, 8) + "' And Sno='" + Mid(TxtOrdNumber.text, 23, 5) + "' And Srl='" + Right(TxtOrdNumber.text, 6) + "'"
        Dim mUpdate As New ADODB.Recordset
        Dim m1 As New ADODB.Recordset
        
'        OpenRsChange mUpdate, "Stock", "OrdNumber in (" + txtWOOrderNo.text + ") and SubType = '" + gSubtype + "' Group By OrdNumber ", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
'        If mUpdate.EOF = False Then
'          mUpdate.MoveFirst
'          Do While mUpdate.EOF <> True
'                Dim Oqty As String
'                Oqty = Val(mUpdate!Qty)
'                If UCase(gEntrymode) = "ADD" Then
'                    CnnDatabase.Execute "Update OrdersStk Set Pending= Pending + " + Oqty + " Where Yearcode+Type+Prefix+Sno+srl = '" + mUpdate!OrdNumber + "'"
'                End If
'                mUpdate.MoveNext
'          Loop
'        End If
'        mUpdate.Close
        .Execute "Delete From Planningcopyref where chlnbranch = '" + gBranch + "' And ChlnDate = '" + Format(txtDocDate.mDate, "DD-MMM-YYYY") + "' And Chlnno = '" + gSrl + "'"
        .Execute "Delete from Sales where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        .Execute "Delete from Stock where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        .Execute "Delete from AddonOC where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        .Execute "Delete from Addon@D where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        .Execute "Delete from StockExcise where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        
    .CommitTrans
    End With
    cmdExit_Click
End Sub
Private Sub txtValue_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Grid.Rows = 2 And Grid.TextMatrix(1, 1) = "" Then Exit Sub
        Grid.TextMatrix(mRow, mCol) = txtValue.text
'      If mCol = 6 Or mCol = 4 Then
'        Dim mEquation As String
'        Dim mxOd As String
'        If mCol = 4 Then
'            mEquation = FindValue("Select Equation from unitconversion where code = '" + Grid.TextMatrix(mRow, 2) + "' and ShortName = 'kgs' and Unit1Code = 'mtr' ")
'        Else
'            mEquation = FindValue("Select RevEquation from unitconversion where code = '" + Grid.TextMatrix(mRow, 2) + "' and ShortName = 'kgs' and Unit1Code = 'mtr' ")
'        End If
'            If mEquation <> "" Then
'                    If InStr(1, UCase(mEquation), "OD") <> 0 Then
'                        mxOd = Mid(Grid.TextMatrix(mRow, 20), InStr(1, Grid.TextMatrix(mRow, 20), "XOD") + 1, Len(Grid.TextMatrix(mRow, 20)))
'                        mxOd = Mid(mxOd, InStr(1, mxOd, "~") + 1, InStr(1, mxOd, "^") - InStr(1, mxOd, "~") - 1)
'                        mEquation = Replace(UCase(mEquation), "OD", mxOd)
'                    End If
'
'                    If InStr(1, UCase(mEquation), "THK") <> 0 Then
'                        mxOd = Mid(Grid.TextMatrix(mRow, 20), InStr(1, UCase(Grid.TextMatrix(mRow, 20)), "XTHK") + 1, Len(Grid.TextMatrix(mRow, 20)) - 1)
'                        mxOd = Mid(mxOd, InStr(1, mxOd, "~") + 1, InStr(1, mxOd, "^") - InStr(1, mxOd, "~") - 1)
'                        mEquation = Replace(UCase(mEquation), "THK", mxOd)
'                    End If
'
'                    If InStr(1, UCase(mEquation), "LENGTH") <> 0 Then
'                        mxOd = Mid(Grid.TextMatrix(mRow, 20), InStr(1, UCase(Grid.TextMatrix(mRow, 20)), "XLENGTH") + 1, Len(Grid.TextMatrix(mRow, 20)) - 1)
'                        mxOd = Mid(mxOd, InStr(1, mxOd, "~") + 1, InStr(1, mxOd, "^") - InStr(1, mxOd, "~") - 1)
'                        mEquation = Replace(UCase(mEquation), "LENGTH", mxOd)
'                    End If
'                    If InStr(1, UCase(mEquation), "QTY") <> 0 And InStr(1, UCase(mEquation), "QTY2") = 0 Then
'                        mEquation = Replace(UCase(mEquation), "QTY", Grid.TextMatrix(mRow, 4))
'                    End If
'                    If InStr(1, UCase(mEquation), "QTY2") <> 0 Then
'                        mEquation = Replace(UCase(mEquation), "QTY2", Grid.TextMatrix(mRow, 6))
'                    End If
'                    If InStr(1, UCase(mEquation), "RADIUS") <> 0 Then
'                        mxOd = Mid(Grid.TextMatrix(mRow, 20), InStr(1, UCase(Grid.TextMatrix(mRow, 20)), "XRADIUS") + 1, Len(Grid.TextMatrix(mRow, 20)) - 1)
'                        mxOd = Mid(mxOd, InStr(1, mxOd, "~") + 1, InStr(1, mxOd, "^") - InStr(1, mxOd, "~") - 1)
'                        mEquation = Replace(UCase(mEquation), "RADIUS", mxOd)
'                    End If
'            End If
'                    On Error Resume Next
'                    If mEquation <> "" Then
'                        If mCol = 6 Then
'                            Grid.TextMatrix(mRow, 4) = Round(FindValue("Select " + mEquation + ""), 3)
'                        ElseIf mCol = 4 Then
'                            Grid.TextMatrix(mRow, 6) = Round(FindValue("Select " + mEquation + ""), 3)
'                        End If
'                    End If
    ' End If
    QtyCalc
    txtValue.Visible = False
    End If
End Sub



Private Sub txtWonumber_DblClick()
    'Raw Material Issue Type = Set Chalallan's DocTypes.AssType
    'Finish Material Receive In = Set Chalallan's DocTypes.AssType
    txtWonumber.text = ""
    Grid.Clear
    Grid.Rows = 2
    gridsetting
    mPartycode = FindValue("Select code from Master where name='" + cmbParty.text + "' and Flag='L'")
    If BlankStringValidation(mPartycode, "Party") = False Then Exit Sub
    
    With frmpickdata
        .Tag = "ChildWorkOrder"
        .mPartycode = mPartycode
        .mRepCode = ""
        '.mMultiSelect = False
        .mMultiSelect = True
        .Show vbModal
        If .Tag <> "" Then
            Dim mRMItem As String, mRMIssueType As String, mFinalStore As String, mFinishType As String, mFinishCode As String
            Dim mWType As String, mWYearCode As String, mWPrefix As String, mWSrl As String, mSno As String, rsData As New ADODB.Recordset
            txtWonumber.text = .Tag
            '00101042012WRK
            'mWYearCode = Left(txtWonumber.text, 11)
            mWType = Mid(txtWonumber.text, 13, 3)
           
            mOrganiser = FindData("WorkOrder", "Organiser", "Branch = '" + gBranch + "' And YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ")")
            
            mPlanningCopy = ""
            
            OpenRsView rsData, "WorkOrder", "Branch ='" + gBranch + "' And YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ") and Organiser='" + mOrganiser + "' And Pending <> Qty ", , "YearCode+Type+Prefix+Srl as DocNo"
            If rsData.EOF = False Then
                rsData.MoveFirst
                Do While rsData.EOF = False
                    mPlanningCopy = rsData!docno + "~"
                    rsData.MoveNext
                Loop
            End If
            rsData.Close
            
            mRMIssueType = FindValue("Select IsNull(AssType,'') from DocTypes where Code='" + Left(CmbType.text, 3) + "' and Branch='" + gBranch + "'")
            'mRMItem = FindValue("Select IsNull(Code,'') from WorkOrderStk where Branch ='" + gBranch + "' And YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ")")
            mFinishCode = FindValue("Select IsNull(Code,'') from WorkOrder where Branch ='" + gBranch + "' And YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ") And Pending = 0")
            mFinalStore = FindValue("Select IsNull(DefaultStore,'') from DocTypes where Code='" + Left(CmbType.text, 3) + "' and Branch='" + gBranch + "' ")
            
            mWType = Mid(.Tag, 13, 3)
            
            mFinishType = FindValue("Select IsNull(AssType,'') from DocTypes where Code='" + mWType + "' and Branch='" + gBranch + "'")
            
            txtWonumber.text = .Tag
            mOA = txtWOOrderNo.text
            'If Val(FindValue("Select IsNull(Rate,0) From Ordersstk Where Branch ='" + gBranch + "' And Yearcode+Type+Prefix+Sno+srl in (" + txtWOOrderNo.text + ")")) <> 0 Then
            '    mRate = FindValue("Select IsNull(Rate,0) From Ordersstk Where Branch ='" + gBranch + "' And Yearcode+Type+Prefix+Sno+srl in (" + txtWOOrderNo.text + ")")
            'End If
            If txtWonumber.text <> "" Then
            
                 Dim mStr1 As String
                 'finish
                
'                    mStr1 = "Select ' ' as Batch,0 as Wt,Stock.Code,Stock.XTHK,Stock.XGRADE,stock.XLength,stock.XNOI,stock.XOD,stock.XRadius,stock.XSPEC,stock.XWFI," _
'                            & " W.WoParent as Wonumber,SUM(Stock.Qty) as Qty,SUM(stock.Qty2) as Qty2,O.unit2,W1.WoParent as OrdNumber   From Stock" _
'                            & " Inner Join WorkOrder W on W.Branch = Stock.Branch And W.YearCode+W.Type+W.Prefix+W.Srl = Stock.WONumber" _
'                            & " Inner Join Workorder W1 on W.Branch = W1.Branch And W1.YearCode+W1.Type+W1.Sno+W1.Srl = W.WOParent " _
'                            & " Left Outer Join Ordersstk O on W1.Branch = O.Branch And O.YearCode+O.Type+O.Prefix+O.Sno+O.Srl = W1.WOParent " _
'                            & " Where Stock.Branch = '" + gBranch + "' And Stock.Store = '" + mFinalStore + "' And Stock.Wonumber in (" + txtWonumber.text + ") And Len(Stock.WONumber)>10 and Stock.Qty>0 And Stock.notinstock = 0 " _
'                            & " And Stock.Wasteflag = '' And Stock.Wonumber in (Select Planningcopyno From YieldSheet) " _
'                            & " Group By Stock.Code,Stock.XTHK,Stock.XGRADE,stock.XLength,stock.XNOI,stock.XOD,stock.XRadius,stock.XSPEC,stock.XWFI" _
'                            & " ,W.WoParent,O.YearCode,O.Type,O.Prefix,O.Sno,O.Srl,W1.WoParent,O.Unit2  Having SUM(Stock.Qty) > 0 Order By O.Srl,O.Sno"
 '' fix store
                     mStr1 = "Select ' ' as Batch,0 as Wt,Stock.Code,Stock.XTHK,Stock.XGRADE,stock.XLength,stock.XNOI,stock.XOD,stock.XRadius,stock.XSPEC,stock.XWFI," _
                            & " W.WoParent as Wonumber,SUM(Stock.Qty) as Qty,SUM(stock.Qty2) as Qty2,O.unit2,W1.WoParent as OrdNumber   From Stock" _
                            & " Inner Join WorkOrder W on W.Branch = Stock.Branch And W.YearCode+W.Type+W.Prefix+W.Srl = Stock.WONumber" _
                            & " Inner Join Workorder W1 on W.Branch = W1.Branch And W1.YearCode+W1.Type+W1.Sno+W1.Srl = W.WOParent " _
                            & " Left Outer Join Ordersstk O on W1.Branch = O.Branch And O.YearCode+O.Type+O.Prefix+O.Sno+O.Srl = W1.WOParent " _
                            & " Where Stock.Branch = '" + gBranch + "' And Stock.Store in ('100085','100069','100027','100047','100136','100160') And Stock.Wonumber in (" + txtWonumber.text + ") And Len(Stock.WONumber)>10 and Stock.Qty>0 And Stock.notinstock = 0 " _
                            & " And Stock.Wasteflag = '' And Stock.Wonumber in (Select Planningcopyno From YieldSheet) " _
                            & " Group By Stock.Code,Stock.XTHK,Stock.XGRADE,stock.XLength,stock.XNOI,stock.XOD,stock.XRadius,stock.XSPEC,stock.XWFI" _
                            & " ,W.WoParent,O.YearCode,O.Type,O.Prefix,O.Sno,O.Srl,W1.WoParent,O.Unit2  Having SUM(Stock.Qty) > 0 Order By O.Srl,O.Sno "

                       
                       
                       'Wasteflag
                    
'                    mStr1 = "Select ' ' as Batch,0 as Wt,Stock.Code,Stock.XTHK,Stock.XGRADE,stock.XLength,stock.XNOI,stock.XOD,stock.XRadius,stock.XSPEC,stock.XWFI," _
'                            & " w.WoParent as  Wonumber,SUM(Stock.Qty) as Qty,SUM(stock.Qty2) as Qty2,O.unit2,W1.WoParent as OrdNumber   From Stock" _
'                            & " Inner Join WorkOrder W on W.Branch = Stock.Branch And W.YearCode+W.Type+W.Prefix+W.Srl = Stock.WONumber" _
'                            & " Inner Join Workorder W1 on W.Branch = W1.Branch And W1.YearCode+W1.Type+W1.Sno+W1.Srl = W.WOParent " _
'                            & " Left Outer Join Ordersstk O on W1.Branch = O.Branch And O.YearCode+O.Type+O.Prefix+O.Sno+O.Srl = W1.WOParent " _
'                            & " Where Stock.Branch = '" + gBranch + "' And Stock.Store = '" + mFinalStore + "' And Stock.Wonumber in (" + txtWonumber.text + ") And Len(Stock.WONumber)>10 and Stock.Qty>0 And Stock.notinstock = 0 " _
'                            & " And Stock.Wasteflag = 'W' And Stock.Wonumber in (Select Planningcopyno From YieldSheet) " _
'                            & " Group By Stock.Code,Stock.XTHK,Stock.XGRADE,stock.XLength,stock.XNOI,stock.XOD,stock.XRadius,stock.XSPEC,stock.XWFI" _
'                            & " ,W.WoParent,O.YearCode,O.Type,O.Prefix,O.Sno,O.Srl,W1.WoParent,O.Unit2  Having SUM(Stock.Qty) > 0 Order By O.Srl,O.Sno"

                OpenRsView rsData, "", , mStr1
                
                If rsData.EOF = False Then
                    If Grid.Rows > 1 Then
                        If Grid.TextMatrix(1, 2) = "" Then
                            Grid.Rows = 1
                        End If
                    End If
                  '  rsData.Close
                    mSno = Grid.Rows - 1
                    
                   ' rsData.MoveFirst
                    Do While rsData.EOF = False
                       mCRate = 0
                       mRate = 0
                       Dim mWO As String, mWo1 As String
                       'mWO = FindValue("Select Distinct Wonumber From Stock Where branch='" + gBranch + "' and Batch = '" + rsData!Batch + "' and Store = '" + mStore + "' and Wonumber<>''")
                       'mWo1 = FindValue("Select Distinct WoParent From WorkOrder Where branch='" + gBranch + "' and Yearcode+Type+Prefix+srl = '" + mWO + "' and WoParent<>''")
                       mWo1 = rsData!WoNumber
                       'mOA = FindValue("Select Distinct WoParent From WorkOrder Where branch='" + gBranch + "' and Yearcode+Type+Sno+srl = '" + mWo1 + "' and WoParent<>''")
                       mOA = rsData!OrdNumber
                       
                       Dim mOARec As New ADODB.Recordset, mOQty As Double, mOQty2 As Double
                       Dim mFactor As String
                       mOQty = 0
                       mOQty2 = 0
                       mOARec.Open "Select * From Ordersstk Where branch='" + gBranch + "' and Yearcode+Type+Prefix+Sno+Srl = '" + mOA + "' Order BY Yearcode,Type,Prefix,Srl,Sno", CnnDatabase, adOpenDynamic, adLockReadOnly
                       If mOARec.EOF <> True Then
                            Do While mOARec.EOF <> True
                                mPerUnit = mOARec.Fields("PerUnit")
                                mDiscPer = mOARec.Fields("Disc")
                                mTaxCode = mOARec.Fields("TaxCode")
                                mSalesMan = mOARec.Fields("Salesman")
                                mUnit = mOARec.Fields("Unit")
                                mUnit2 = mOARec.Fields("Unit2")
                                mRateon = mOARec.Fields("Rateon")
                                mRate = mOARec.Fields("Rate")
                                mCRate = mOARec.Fields("CRate")
                                mUnitRate = mOARec.Fields("UnitRate")
                                mCurrName = mOARec.Fields("CurrName")
                                mCurrRate = mOARec.Fields("CurrRate")
                                mAltAdd = ""
                                mDelyAdd = ""
                                mFactor = mOARec.Fields("Factor")
                                mOQty = mOARec.Fields("Pending")
                                mOARec.MoveNext
                            Loop
                       End If
                       mOARec.Close
                       
                       mAltAddnew = FindValue("Select AltAddress From Orders Where Branch = '" + gBranch + "' And Yearcode+Type+Prefix = Left('" + mOA + "',22) and Srl = right('" + mOA + "',6)")
                       mDelyAltaddnew = FindValue("Select DelyAltAdd From Orders Where Branch = '" + gBranch + "' And Yearcode+Type+Prefix = Left('" + mOA + "',22) and Srl = right('" + mOA + "',6)")
                       
                       
                       Dim mState As String
                       
                       mState = FindValue("Select isnull(State,'') From Address WHere Code = '" + mPartycode + "' and sno ='" + mAltAddnew + "'")
                       
                       
                       LblCurrName.Caption = mCurrName
                       LblCurrRate.Caption = mCurrRate
                       
                       mNetAmt = 0
                       'mSno = GetSnoIncrease(mSno, 5)
                       Grid.Rows = Grid.Rows + 1
                       mRow = Grid.Rows - 1
                       mSno = FindSno(mRow - 1)
                       Grid.TextMatrix(mRow, 1) = mSno
                       Grid.TextMatrix(mRow, 2) = rsData!Code
                       Grid.TextMatrix(mRow, 3) = rsData!Batch
                       
                       'modified by ritesh on 14-Jul-2011
                       Grid.TextMatrix(mRow, 5) = rsData!wt
                        Dim mequation As String
                        
                        mequation = FindValue("Select Equation from unitconversion where code = '" + Grid.TextMatrix(mRow, 2) + "' and ShortName = 'kgs' and Unit1Code = 'mtr' ")
                            
                        If mequation <> "" Then
                            If InStr(1, UCase(mequation), "OD") <> 0 Then
                                mequation = Replace(UCase(mequation), "OD", rsData!xOd)
                            End If
                            If InStr(1, UCase(mequation), "THK") <> 0 Then
                                mequation = Replace(UCase(mequation), "THK", rsData!xThk)
                            End If
                            If InStr(1, UCase(mequation), "LENGTH") <> 0 Then
                                mequation = Replace(UCase(mequation), "LENGTH", rsData!xLength)
                            End If
                            If InStr(1, UCase(mequation), "QTY") <> 0 Then
                                mequation = Replace(UCase(mequation), "QTY", rsData!Qty)
                            End If
                            If InStr(1, UCase(mequation), "QTY2") <> 0 Then
                                mequation = Replace(UCase(mequation), "QTY2", rsData!Qty2)
                            End If
                            If InStr(1, UCase(mequation), "RADIUS") <> 0 Then
                                mequation = Replace(UCase(mequation), "RADIUS", rsData!xRadius)
                            End If
                        End If
                        If UCase(mPerUnit) <> UCase(mUnit) Then
                                If mequation <> "" Then
                                    Grid.TextMatrix(mRow, 4) = rsData!Qty
                                    Grid.TextMatrix(mRow, 6) = Val(FindValue("Select " + mequation + ""))
                                Else
                                    Grid.TextMatrix(mRow, 4) = rsData!Qty
                                    Grid.TextMatrix(mRow, 6) = Val(rsData!Qty2)
                                End If
                        Else
                                Grid.TextMatrix(mRow, 4) = rsData!Qty
                                Grid.TextMatrix(mRow, 6) = Val(rsData!Qty2)
                        End If
                       
                       Dim mExpDate As Date, mMfgDate As Date
                    
                       Grid.ColWidth(7) = 100
                       Grid.TextMatrix(mRow, 7) = mFactor
                       
                       Grid.TextMatrix(mRow, 8) = mUnitRate
                       
                       Grid.TextMatrix(mRow, 9) = mOA
                       
                       
                       
                       If UCase(mPerUnit) <> UCase(mUnit2) Then
                           If UCase(mCurrName) <> "INR" Then
                               mNetAmt = Val(Grid.TextMatrix(mRow, 4)) * Val(mUnitRate)
                           Else
                               mNetAmt = Val(Grid.TextMatrix(mRow, 4)) * Val(mUnitRate)
                           End If
                       Else
                           If UCase(mCurrName) <> "INR" Then
                               mNetAmt = (Grid.TextMatrix(mRow, 6)) * Val(mUnitRate)
                           Else
                               mNetAmt = Val(Grid.TextMatrix(mRow, 6)) * Val(mUnitRate)
                           End If
                       End If
                       Grid.TextMatrix(mRow, 10) = ""
                       If UCase(mCurrName) <> "INR" Then
                           Grid.TextMatrix(mRow, 11) = Val(mCRate)
                       Else
                           Grid.TextMatrix(mRow, 11) = Val(mRate)
                       End If
                       
                       Grid.TextMatrix(mRow, 12) = Val(mDiscAmt)
                       Grid.TextMatrix(mRow, 13) = Val(mDiscPer)
                       Grid.TextMatrix(mRow, 14) = mPerUnit
                       Grid.TextMatrix(mRow, 15) = mTaxCode
                       Grid.TextMatrix(mRow, 16) = mUnit
                       Grid.TextMatrix(mRow, 17) = mUnit2
                       Grid.TextMatrix(mRow, 21) = rsData!WoNumber
                       Grid.TextMatrix(mRow, 22) = mCurrRate
                       
                       
                       Dim mHSNCode As String
                       mHSNCode = FindValue("Select isnull(HSNCode,'') From ITemmaster Where Code='" + rsData!Code + "'")
                       Grid.TextMatrix(mRow, 25) = mHSNCode
                       Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                       mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                       If mHSNRec.EOF <> True Then
                        LblState.Caption = mState
                        If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                            mCGSTRate = mHSNRec!CGSTRate
                            mSGSTRate = mHSNRec!SGSTRate
                            Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                            Grid.TextMatrix(mRow, 27) = Round(mNetAmt * Val(mSGSTRate) / 100, 2)
                            Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                            Grid.TextMatrix(mRow, 29) = Round(mNetAmt * Val(mCGSTRate) / 100, 2)
                        Else
                            mIGSTRate = mHSNRec!IGSTrate
                            Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                            Grid.TextMatrix(mRow, 31) = Round(mNetAmt * Val(mIGSTRate) / 100, 2)
                        End If
                       End If
                       mHSNRec.Close
                       
                       Grid.TextMatrix(mRow, 18) = Val(mNetAmt)
                       Grid.TextMatrix(mRow, 32) = Val(mNetAmt) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                       Grid.ColWidth(18) = 1500
                       
                       Grid.TextMatrix(Grid.Rows - 1, 20) = ""
                       For i = 0 To rsData.Fields.Count - 1
                            If Left(UCase(rsData.Fields(i).Name), 1) = "X" Then
                                Grid.TextMatrix(Grid.Rows - 1, 20) = Grid.TextMatrix(Grid.Rows - 1, 20) + rsData.Fields(i).Name + "~" + rsData.Fields(i).Value + "^"
                            End If
                       Next
                        
                        FrmItemAddon.mOrdno = Grid.TextMatrix(mRow, 9)
                        FrmItemAddon.mItemCode = Grid.TextMatrix(mRow, 2)
                        FrmItemAddon.mSno = Grid.TextMatrix(mRow, 1)
                        FrmItemAddon.PickData1
                        rsData.MoveNext
                    Loop
                End If
                rsData.Close
                
                'Dim mONOCheck As String
                'mONOCheck = Left(mOA, 22) + Mid(mOA, 28, Len(mOA) - 1)
                FrmAddon.mOAno = Left(Grid.TextMatrix(mRow, 9), 22) + Right(Grid.TextMatrix(mRow, 9), 6)
                FrmAddon.PickData
                        
            Else
                MsgBox "RM Issue should be match with Mfg+Wastage", vbOKOnly + vbInformation
            End If
        End If
    End With
    Unload frmpickdata
    
    Dim mONO As String
    mONO = Left(mOA, 22) + Mid(mOA, 28, Len(mOA) - 1)
    
                       mOARec.Open "Select * From Orders Where branch='" + gBranch + "' and Yearcode+Type+Prefix+Srl = '" + mONO + "' Order BY Yearcode,Type,Prefix,Srl", CnnDatabase, adOpenDynamic, adLockReadOnly
                       If mOARec.EOF <> True Then
                            Do While mOARec.EOF <> True
                                If Val(mOARec!Amt3) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "PackingChargesGST"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt3
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt3
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                    Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='PackingChargesGST'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt3) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt3) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt3) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt3)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt3) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
                                'Freight
                                If Val(mOARec!Amt4) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "FreightCharges(GST)"

                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt4
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt4
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='FreightCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt4) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt4) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt4) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt4)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt4) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
                               'Inspection Charges
                                If Val(mOARec!Amt5) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "InspectionCharges(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt5
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt5
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='InspectionCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt5) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt5) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt5) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt5)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt5) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
                               'Packing Charges %
                                If Val(mOARec!Amt9) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "PackingCharges%(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Val9
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Val9
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='PackingCharges%(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Val9) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Val9) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Val9) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Val9)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Val9) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
                                'EDDY
                                If Val(mOARec!Amt6) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "EddyCurrentTesting(GST)"

                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt6
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt6
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='EddyCurrentTesting(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt6) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt6) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt6) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt6)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt6) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
                                'Other
                                If Val(mOARec!Amt7) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "OtherCharges(GST)"


                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt7
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt7
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='OtherCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt7) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt7) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt7) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt7)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt7) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
'Eddy %
                                If Val(mOARec!Amt11) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "EddyCurrent%(GST)"

                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Val11
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Val11
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='EddyCurrent%(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Val11) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Val11) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Val11) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Val11)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Val11) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
'Ubend rate
                                If Val(mOARec!Amt13) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "UBend(GST)"


                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt12 * mOARec!Amt13
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt12 * mOARec!Amt13
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='UBend(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt12 * mOARec!Amt13) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt12 * mOARec!Amt13) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt12 * mOARec!Amt13) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt12 * mOARec!Amt13)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt12 * mOARec!Amt13) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
'Cartage
                                If Val(mOARec!Amt14) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "Cartage(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt14
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt14
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='Cartage(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt14) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt14) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt14) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt14)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt14) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
'color coding
                                If Val(mOARec!Amt15) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "ColourCoding(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt15
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt15
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='ColourCoding(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt15) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt15) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt15) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt15)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt15) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
'UTTesting(GST)
                                If Val(mOARec!Amt16) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "UTTesting(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt16
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt16
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='UTTesting(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt16) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt16) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt16) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt16)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt16) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
'other charges %(GST)
                                If Val(mOARec!Amt17) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "OtherCharges(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!val17
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!val17
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='OtherCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!val17) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!val17) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!val17) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!val17)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!val17) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
'P.M.I Charges
                                If Val(mOARec!Amt18) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "PMICharges(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt18
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt18
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='PMICharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt18) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt18) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt18) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt18)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt18) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
'IGCCharges(GST)
                                If Val(mOARec!Amt19) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "IGCCharges(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt19
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt19
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='IGCCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt19) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt19) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt19) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt19)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt19) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
'ImpactTestCharges(GST)
                                If Val(mOARec!Amt20) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "ImpactTestCharges(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt20
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt20
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='ImpactTestCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt20) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt20) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt20) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt20)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt20) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If

'Freight(GST)
                                If Val(mOARec!Amt21) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "FreightCharges(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt21
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt21
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='FreightCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt21) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt21) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt21) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt21)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt21) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
'Rediography Charges
                                If Val(mOARec!Amt22) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "RadiographyCharges(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt22
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt22
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='RadiographyCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt22) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt22) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt22) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt22)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt22) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
                                
                                'Testing Charges

                                If Val(mOARec!Amt23) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "TestingCharges(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt23
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt23
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='TestingCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt23) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt23) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt23) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt23)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt23) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
                                
'Fix Length Charges

                                If Val(mOARec!Amt24) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "FixLengthCharges(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt24
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt24
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='FixLengthCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt24) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt24) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt24) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt24)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt24) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
                                
                                'Fix Length Charges
                                If Val(mOARec!Amt27) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "IBRCharges(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Amt27
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Amt27
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='IBRCharges(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Amt27) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Amt27) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Amt27) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt27)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt27) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
                                'TestingCharges%(GST)
                                If Val(mOARec!Amt28) <> 0 Then
                                    Grid.Rows = Grid.Rows + 1
                                    mRow = Grid.Rows - 1
                                    mSno = FindSno(mRow - 1)
                                    Grid.TextMatrix(mRow, 1) = GetSnoIncrease(mSno, 5)
                                    Grid.TextMatrix(mRow, 2) = "TestingCharges%(GST)"
                                    Grid.TextMatrix(mRow, 3) = ""
                                    Grid.TextMatrix(mRow, 5) = "0"
                                    Grid.TextMatrix(mRow, 4) = 1
                                    Grid.TextMatrix(mRow, 6) = 0
                                    Grid.TextMatrix(mRow, 7) = 1
                                    Grid.TextMatrix(mRow, 8) = mOARec!Val28
                                    Grid.TextMatrix(mRow, 9) = mONO
                                    Grid.TextMatrix(mRow, 10) = ""
                                    Grid.TextMatrix(mRow, 11) = mOARec!Val28
                                    Grid.TextMatrix(mRow, 12) = 0
                                    Grid.TextMatrix(mRow, 13) = 0
                                    Grid.TextMatrix(mRow, 14) = "OTH"
                                    Grid.TextMatrix(mRow, 15) = ""
                                    Grid.TextMatrix(mRow, 16) = "OTH"
                                     Grid.TextMatrix(mRow, 17) = ""
                                    Grid.TextMatrix(mRow, 21) = ""
                                    Grid.TextMatrix(mRow, 22) = mCurrRate

                                     'Dim mSACCode As String
                                    mSACCode = FindValue("Select isnull(HSNCode,'') From Itemmaster Where Code='TestingCharges%(GST)'")
                                    Grid.TextMatrix(mRow, 25) = mSACCode
                                    'Dim mHSNRec As New ADODB.Recordset, mSGSTRate As String, mCGSTRate As String, mIGSTRate As String
                                    mHSNRec.Open "Select * From HSNRates Where Code ='" + mHSNCode + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                                    If mHSNRec.EOF <> True Then
                                     LblState.Caption = mState
                                     If UCase(LTrim(RTrim(mState))) = "GUJARAT" Then
                                         mCGSTRate = mHSNRec!CGSTRate
                                         mSGSTRate = mHSNRec!SGSTRate
                                         Grid.TextMatrix(mRow, 26) = Val(mSGSTRate)
                                         Grid.TextMatrix(mRow, 27) = Round(Val(mOARec!Val28) * Val(mSGSTRate) / 100, 2)
                                         Grid.TextMatrix(mRow, 28) = Val(mCGSTRate)
                                         Grid.TextMatrix(mRow, 29) = Round(Val(mOARec!Val28) * Val(mCGSTRate) / 100, 2)
                                     Else
                                         mIGSTRate = mHSNRec!IGSTrate
                                         Grid.TextMatrix(mRow, 30) = Val(mIGSTRate)
                                         Grid.TextMatrix(mRow, 31) = Round(Val(mOARec!Val28) * Val(mIGSTRate) / 100, 2)
                                     End If
                                    End If
                                    mHSNRec.Close
                                    Grid.TextMatrix(mRow, 18) = Val(mOARec!Amt28)
                                    Grid.TextMatrix(mRow, 32) = Val(mOARec!Amt28) + Val(Grid.TextMatrix(mRow, 31)) + Val(Grid.TextMatrix(mRow, 29)) + Val(Grid.TextMatrix(mRow, 27))
                                End If
                                
                                mOARec.MoveNext
                            Loop
                       End If
                       mOARec.Close
                       
    
    QtyCalc
    If Grid.Rows <= 1 Then Grid.Rows = 2
    Grid.FixedRows = 1
End Sub
Private Sub txtWOOrderNo_DblClick()
    txtWOOrderNo.text = ""
    mPartycode = FindValue("Select code from Master where name='" + cmbParty.text + "' and Flag='L'")
    For i = 0 To ListParty.ListCount - 1
        If ListParty.Selected(i) = True Then
            ListParty.ListIndex = i
            mCode = FindValue("Select Code From Master Where Name =  '" + ListParty.text + "'")
            mName = mName + mCode
        End If
    Next
    
    mName = mName + mPartycode
    gType = Mid(CmbType.text, 1, 3)
    If mName = "" Then Exit Sub
    cmbParty.Enabled = False
    With frmpickdata
        .mMultiSelect = True
        .mRepCode = "PICKDATA - ORDER"
        .mRepStr = " from OrdersStk as a" & _
            " inner join itemmaster on itemmaster.code=a.code"
            ''" where a.branch = '" + gBranch + "' And Charindex(a.Party,'" + mName + "')<>0 and a.subtype='OS' and a.Pending>0 And  A.cancflag = 0 and a.closeflag=0 " &
            If gType = "OCL" Then
                .mRepStr = .mRepStr + " where a.branch = '" + gBranch + "' And Charindex(a.Party,'" + mName + "')<>0 and a.subtype='OS' and a.Pending>0 And  A.cancflag = 0 and a.closeflag=0 and a.type in ('OEP',  'SET',  'HEM',  'HEF',  'HEU',  'SPP',  'SPM',  'PSF',  'PSU',  'BEW',  'BEM',  'BEF',  'BEU',  'AEW',  'AMW',  'AFW',  'AUW',  'TEW',  'TMW',  'TFW',  'TUW',  'DEW',  'DMW',  'DFW',  'DUW') "
            ElseIf gType = "PS1" Then
                .mRepStr = .mRepStr + " where a.branch = '" + gBranch + "' And Charindex(a.Party,'" + mName + "')<>0 and a.subtype='OS' and a.Pending>0 And  A.cancflag = 0 and a.closeflag=0 and a.type in ('WES',  'WBM',  'WBF',  'WBU',  'SEB',  'WPE')"
            ElseIf gType = "PS2" Then
                .mRepStr = .mRepStr + " where a.branch = '" + gBranch + "' And Charindex(a.Party,'" + mName + "')<>0 and a.subtype='OS' and a.Pending>0 And  A.cancflag = 0 and a.closeflag=0 and a.type in ('WDS',  'WPS',  'SDB',  'WSO')"
            ElseIf gType = "RCL" Then
                .mRepStr = .mRepStr + " where a.branch = '" + gBranch + "' And Charindex(a.Party,'" + mName + "')<>0 and a.subtype='OS' and a.Pending>0 And  A.cancflag = 0 and a.closeflag=0 and a.type in ('ODS',  'GOS',  'SSO',  'FSO',  'DPI',  'DTF',  'MSO',  'DOH',  'ODW')"
            ElseIf gType = "SDC" Then
                .mRepStr = .mRepStr + " where a.branch = '" + gBranch + "' And Charindex(a.Party,'" + mName + "')<>0 and a.subtype='OS' and a.Pending>0 And  A.cancflag = 0 and a.closeflag=0 and a.type in ('OES',  'EPI',  'DPF',  'BSM',  'BSF',  'BSU',  'EOH',  'EOM',  'EOF',  'EOU',  'OEW')"
            ElseIf gType = "TCL" Then
                .mRepStr = .mRepStr + " where a.branch = '" + gBranch + "' And Charindex(a.Party,'" + mName + "')<>0 and a.subtype='OS' and a.Pending>0 And  A.cancflag = 0 and a.closeflag=0 and a.type in ('ODP',  'GOP',  'PSO',  'SDT',  'SPR',  'BDW',  'ADW',  'TDW',  'DRW')"
            End If
             .mRepStr = .mRepStr + " order by a.Yearcode,a.srl,A.Sno"
        .lblheading.Caption = "Pick from Orders"
        .mMultiSelect = True
        .Tag = "SOrder"
        .Show vbModal
        If .Tag <> "" Then
            txtWOOrderNo.text = .Tag
            mOrdNumber = ""
            mOrdNumber = Mid(.Tag, 1, Len(.Tag))
            mWoCOde = ""
            mWONumber = ""
            OpenRsView rsFind, "WorkOrder", "WOParent in (" + mOrdNumber + ") And Branch ='" + gBranch + "'", , "Code,WOParent,YearCode,Type,Prefix,Srl"
            If rsFind.EOF = False Then
                rsFind.MoveFirst
                Do While rsFind.EOF = False
                    mWoCOde = mWoCOde + "'" + rsFind!Code + "',"
                    mWONumber = mWONumber + "'" + rsFind!YearCode + rsFind!Type + rsFind!Prefix + rsFind!srl + "',"
                    rsFind.MoveNext
                Loop
                If mWONumber <> "" Then mWONumber = Mid(mWONumber, 1, Len(mWONumber) - 1)
                If mWoCOde <> "" Then mWoCOde = Mid(mWoCOde, 1, Len(mWoCOde) - 1)
            End If
            rsFind.Close
        End If
    End With
    Unload frmpickdata
    cmdSave.Enabled = True
End Sub
