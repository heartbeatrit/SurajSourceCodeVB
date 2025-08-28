VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmSaleChalan 
   BackColor       =   &H00C0C0C0&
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
      Height          =   360
      Left            =   11760
      TabIndex        =   51
      Top             =   8640
      Width           =   1455
   End
   Begin VB.TextBox txtChlnQty2 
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
      Left            =   13320
      Locked          =   -1  'True
      TabIndex        =   50
      Top             =   8640
      Width           =   1575
   End
   Begin VB.ComboBox CmbExcise 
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
      Height          =   330
      ItemData        =   "FrmSaleChalan.frx":000C
      Left            =   1920
      List            =   "FrmSaleChalan.frx":0016
      Style           =   2  'Dropdown List
      TabIndex        =   48
      Top             =   2040
      Width           =   1455
   End
   Begin VB.Frame FrameWorkOrder 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      Height          =   975
      Left            =   240
      TabIndex        =   33
      Top             =   2400
      Visible         =   0   'False
      Width           =   15495
      Begin VB.TextBox txtWOOrderDate 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8520
         TabIndex        =   46
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox txtWOOrderNo 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   1680
         TabIndex        =   45
         Top             =   600
         Width           =   4815
      End
      Begin VB.TextBox txtLoss 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   12360
         TabIndex        =   42
         Top             =   120
         Width           =   1215
      End
      Begin VB.TextBox txtWastage 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   9840
         TabIndex        =   40
         Top             =   120
         Width           =   1215
      End
      Begin VB.TextBox txtMfg 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   7440
         TabIndex        =   38
         Top             =   120
         Width           =   1215
      End
      Begin VB.TextBox txtRMIssue 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   5280
         TabIndex        =   36
         Top             =   120
         Width           =   1215
      End
      Begin VB.TextBox txtWONumber 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   1680
         TabIndex        =   35
         Top             =   120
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
         Top             =   600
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
         Top             =   120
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
      Height          =   360
      Left            =   8040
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
      Width           =   2535
   End
   Begin VB.ComboBox CmbParty 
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
      Height          =   360
      Left            =   1920
      TabIndex        =   15
      Top             =   1080
      Width           =   1575
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   4935
      Left            =   240
      TabIndex        =   8
      Top             =   3480
      Width           =   15375
      _ExtentX        =   27120
      _ExtentY        =   8705
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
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
      Left            =   0
      TabIndex        =   0
      Top             =   9180
      Width           =   16215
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
         ContainerID     =   1903204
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
         ContainerID     =   1903204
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
         ContainerID     =   1903204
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
         ContainerID     =   1903204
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
         ContainerID     =   1903204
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
      ContainerID     =   265338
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
      Height          =   1260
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
      Top             =   2040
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
      Left            =   9600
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
      Left            =   5400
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
    Dim mTempItemAddon As String
    Dim wt As String, abc As String, mCode As String, mName As String, mOrdNumber As String
    Dim rsFind As New ADODB.Recordset
    Dim rsFind1 As New ADODB.Recordset
    Dim rsFind2 As New ADODB.Recordset
    Dim mVatCode As String, mPartyCode As String, mItemCode As String
    Dim mRate As Currency, mDiscPer As Currency, mDiscAmt As Currency
    Dim mPerUnit As String, mStore As String, mSalesMan As String, mBroker As String
    Dim mRow As Integer, Entrymode As String
    Dim mprefix As String, mtype As String, msrl As String, mYearCode As String
    Dim msqlstr As String, i As Integer, mOrdDate As String
    Dim mQty As Currency, mqty2 As Currency
    Dim mTaxCode As String, mTaxAmt As Currency, mAddTax As Currency
    Dim mTaxable As Currency, mPct As Currency, mWONumber As String
    Dim mCol As Integer, mPlanningCopy As String, mOrganiser As String
    
Private Sub cmbParty_Click()
    ListParty.Visible = False
    lblPartyList.Visible = False
End Sub

Private Sub CmbParty_LostFocus()
    If gCompany = "SURAJ" Then Exit Sub
    
    Dim PartyCode As String
    PartyCode = FindValue("Select HeadCode From Master Where Name = '" + CmbParty.text + "'")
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

Private Sub cmbType_Click()
    DefVarType
End Sub

Private Sub cmdaddon_Click()
     'Load FrmAddon
     FrmAddon.Show vbModal
End Sub

Private Sub cmdcancel_Click()
    CmbParty.Enabled = True
    TxtOrdNumber.text = ""
    TxtBatch.text = ""
    Grid.Rows = 2
    Grid.FixedRows = 1
End Sub

Private Sub cmdexit_Click()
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
    Grid.RemoveItem Grid.RowSel
End Sub

Private Sub cmdProdEdit_Click()
    mRow = Grid.RowSel
    'mCol = Grid.ColSel
    With FrmSalesChallanAddon
        .mItemCode = Grid.TextMatrix(mRow, 2)
        .mSno = Grid.TextMatrix(mRow, 1)
        .SetData
        .Show vbModal
    End With
End Sub
Private Sub cmdsave_Click()
    If gEntrymode = "Delete" Then
        DeleteTransaction
        Exit Sub
    End If
    
    mtype = Mid(cmbType.text, 1, 3)
    gType = mtype
    
    
    If CmbParty.text = "" Then
        MsgBox "Dear " + gUser + ", No Party selected", vbOKOnly + vbInformation
        CmbParty.SetFocus
        Exit Sub
    End If
    
    'This Validation Compare with Order Qty 05-Oct-2012
'    Dim mOAQTy As Double
'    mOAQTy = FindValue("Select Isnull(Qty,0) From Ordersstk Where Yearcode+type+Prefix+Sno+Srl = '" + txtWOOrderNo + "' And Branch ='" + gBranch + "'")
'    If mQty > mOAQTy Then
'        MsgBox "Dear " + gUser + ", Challan Qty not allowed more than order Qty", vbOKOnly + vbInformation
'        'CmbExcise.SetFocus
'        Exit Sub
'    End If
'
    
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
    
    
    If cmbType.text = "" Then
        MsgBox "No Tr.Type selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    'gYearcode = "0010104" + Format(txtDocDate.mDocDate, "yyyy")
    
    If Entrymode = "Add" Then
        txtSrl.text = FindDocno("select isnull(max(srl),'') as srl from stock where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' And  type='" + gType + "' and prefix='" + mprefix + "'")
        SaveData
    End If
End Sub
Private Function SaveData()
    Dim rssales As New ADODB.Recordset
    Dim mamt As Currency, mTouchValue As Currency, n As Integer, mSno As String
    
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
        txtSrl.text = msrl
    End If
    
    CnnDatabase.BeginTrans
    Dim mCond As String, m As Integer
    
    mCond = " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + mprefix + "' and srl='" + msrl + "'"
    mPartyCode = FindValue("select code from Master where name='" + CmbParty.text + "' and Flag='L'")
    mamt = Round(Val(txtchlnqty.text) * Val(mamt), 0)
    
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
        !Yearcode = gYearcode
        !MainType = "SL"
        !SubType = "OC"
        !Type = mtype
        !Prefix = mprefix
        If gEntrymode = "Add" Then
        !srl = txtSrl.text
        Else
        !srl = msrl
        End If
        !Code = mPartyCode
        !Docdate = txtDocDate.mDocDate
        !Code = mPartyCode
        !CurrName = "INR"
        !CurrRate = 1
        !Docdate = txtDocDate.mDocDate
        !Amt = Round(Val(mamt), 0)
        !Amt1 = Round(Val(mamt), 0)
        !Val1 = Round(Val(mamt), 0)
        !TaxAmt = mTaxAmt
        !TaxCode = mTaxCode
        !Qty = Val(Val(txtchlnqty.text) * -1)
        !taxable = mTaxable
        !Branch = gBranch
        !SalesMan = mSalesMan
        !Chlndate = txtDocDate.mDocDate
        !TouchValue = mTouchValue
        !DelyCode = mPartyCode
        !AmtType = "0"
        !BrAmtType = "FOB"
        !hwserial = gHWSerial
        !hwserial2 = gHWSerial2
        !Party = mPartyCode
        !Qty2 = mqty2 * -1
        !authorise = "A00"
        !authids = gUser
        !enteredby = gUser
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
                !Yearcode = gYearcode
                !MainType = "SL"
                !SubType = "OC"
                !Type = mtype
                !Prefix = mprefix
                If gEntrymode = "Add" Then
                !srl = txtSrl.text
                Else
                !srl = msrl
                End If
                !Code = Grid.TextMatrix(i, 2)
                !sno = mSno
                !Docdate = txtDocDate.mDocDate
                !Party = mPartyCode
                If mFirstSno = False Then
                    !FirstSNo = 1
                    mFirstSno = True
                Else
                    !FirstSNo = 0
                End If
                'add by ritesh on 14-Jul-2011
                !wt = Val(Grid.TextMatrix(i, 5))
                !CurrName = "INR"
                !CurrRate = 1
                !Docdate = txtDocDate.mDocDate
                !Qty = Val(Grid.TextMatrix(i, 4) * -1)
                !Qty2 = Val(Grid.TextMatrix(i, 6) * -1)
                !zQty = !Qty * -1
                !Rate = Val(Grid.TextMatrix(i, 11))
                !Disc = Val(Grid.TextMatrix(i, 13))
                !DiscAmt = Val(Grid.TextMatrix(i, 12))
                mamt = Round(Abs(Val(Grid.TextMatrix(i, 4))) * Val(Grid.TextMatrix(i, 11)), 2)
                !Amt = mamt
                !exciseas = 2
                !Store = mStore
                !OrdNumber = Grid.TextMatrix(i, 9)
                !notinstock = 0
                !TaxAmt = Round(mamt * mPct / 100, 2)
                !TaxCode = Grid.TextMatrix(i, 15)
                !taxable = mamt
                !Branch = gBranch
                !SalesMan = mSalesMan
                !rateper = 1
                !MRP = 0
                !NewRate = Val(Grid.TextMatrix(i, 11))
                !Batch = Grid.TextMatrix(i, 3)
                !ExpDate = txtDocDate.mDocDate
                !mfgdate = txtDocDate.mDocDate
                !Chlndate = txtDocDate.mDocDate
                !OrdDate = txtDocDate.mDocDate
                !Pending = Val(Grid.TextMatrix(i, 4))
                !InvoiceQty = Val(Grid.TextMatrix(i, 4))
                !NewRateEntry = Val(Grid.TextMatrix(i, 10))
                !CRate = !Rate
                !factor = 1
               ' !unitrate = Val(Grid.TextMatrix(i, 3))
                !unitRate = Val(Grid.TextMatrix(i, 11))
                '!ZQty1 = Trim(Str(!Qty))
                !ZQty1 = Val(Grid.TextMatrix(i, 4) * -1)
                !QCDone = 1
                !authorise = "A00"
                !PerUnit = Grid.TextMatrix(i, 14)
                !Unit = Grid.TextMatrix(i, 16)
                !unit2 = Grid.TextMatrix(i, 17)
                !TouchValue = mTouchValue
                '!DelyCode = mPartyCode
                '!BrAmtType = "FOB"
                !hwserial = gHWSerial
                !hwserial2 = gHWSerial2
                !Narr = Grid.TextMatrix(i, 10)
                If gCompany = "SURAJ" Then
                    !Wonumber = Grid.TextMatrix(i, 21)
                    !OrdNumber = Grid.TextMatrix(i, 22)
                    CnnDatabase.Execute "Update OrdersStk set Pending=Pending-" + CStr(Abs(!Qty)) + " where YearCode='" + Mid(!OrdNumber, 1, 11) + "' and Type='" + Mid(!OrdNumber, 12, 3) + "' and Prefix='" + Mid(!OrdNumber, 15, 8) + "' and Sno='" + Mid(!OrdNumber, 23, 5) + "' and Srl='" + Mid(!OrdNumber, 28) + "'"
                End If
                If Grid.Cols = 21 Then
                    mAlloc = Grid.TextMatrix(i, 20)
                    If mAlloc <> "" Then
                        mArr = Split(mAlloc, "^")
                        For n = 0 To UBound(mArr())
                            If InStr(mArr(i), "~") <> 0 Then
                                rssales.Fields(Mid(mArr(i), 1, InStr(mArr(i), "~") - 1)).Value = Mid(mArr(i), InStr(mArr(i), "~") + 1)
                            End If
                        Next
                    End If
                End If
                .Update
            End If
        Next
        .Close
    End With
    
    'AddonOC Update
    'OpenRsView rsFind, "AddonOS", " YearCode='" + Left(txtWOOrderNo.text, 11) + "' And Type='" + Mid(txtWOOrderNo.text, 12, 3) + "' And Prefix='" + Mid(txtWOOrderNo.text, 15, 8) + "' And Srl='" + Right(txtWOOrderNo.text, 6) + "'"
    'OpenRsAdd rssales, "AddonOC", ""
    'With rssales
    '    .AddNew
    '    NullValueChange rssales
    '    !YearCode = gYearcode
    '    !Type = gType
    '    !Prefix = mprefix
    '    If gEntrymode = "Add" Then
    '        !srl = txtsrl.text
    '    Else
    '        !srl = msrl
    ''    End If
    '    !Docdate = txtDocDate.mDocDate
    '
    '    If gCompany = "SURAJ" Then
    '        If rsFind.RecordCount > 0 Then
     '           For m = 0 To .Fields.Count - 1
    '                If UCase(Left(.Fields(m).Name, 1)) = "F" Then
     '                   For n = 0 To rsFind.Fields.Count - 1
      '                      If UCase(.Fields(m).Name) = UCase(rsFind.Fields(n).Name) Then
       '                         .Fields(m) = rsFind.Fields(n)
        '                    End If
         '               Next
          '          End If
           '     Next
            'End If
       ' End I'f
       ' !TouchValue = mTouchValue
       ' !hwserial = gHWSerial
       ' !hwserial2 = gHWSerial2
       ' .Update
       ' .Close
    'End With
    'rsFind.Close
    
    If UCase(gEntrymode) = "ADD" Then
        msrl = txtSrl.text
    End If

    FrmAddon.SaveData gYearcode, "SL", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(txtDocDate.mDate)
    'FrmAddon.SaveData gYearcode, "SL", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(txtDocDate.mDate)
    
    
    Dim mUpdate As New ADODB.Recordset
    Dim m1 As New ADODB.Recordset
    If UCase(gEntrymode) = "ADD" And gCompany <> "SURAJ" Then
        OpenRsChange mUpdate, "Stock", "OrdNumber in (" + txtWOOrderNo.text + ") and SubType = '" + gSubtype + "' Group By OrdNumber ", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
    Else
        OpenRsChange mUpdate, "Stock", "OrdNumber in ('" + txtWOOrderNo.text + "') and SubType = '" + gSubtype + "' Group By OrdNumber ", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
    End If
    If mUpdate.EOF = False Then
    mUpdate.MoveFirst
        Do While mUpdate.EOF <> True
            Dim Oqty As String
            Oqty = Val(mUpdate!Qty)
            CnnDatabase.Execute "Update OrdersStk Set Pending= Pending - " + Oqty + " Where Yearcode+Type+PRefix+Sno+srl = '" + mUpdate!OrdNumber + "'"
            mUpdate.MoveNext
        Loop
    End If
    mUpdate.Close
    
    'Stock Excise
    'If "ABC" = "123" Then
        
    If CmbExcise.text <> "None" Then
    Dim rsExcise As New ADODB.Recordset
        OpenRsAdd rsExcise, "StockExcise", ""
        With rsExcise
            For i = 1 To Grid.Rows - 1
                If Val(Grid.TextMatrix(i, 3)) <> 0 And Grid.TextMatrix(i, 2) <> "" Then
                    .AddNew
                    'NullValueCheck rsExcise
                    NullValueChange rsExcise
                    .Fields("YearCode") = gYearcode
                    .Fields("Branch") = gBranch
                    .Fields("Type") = gType
                    .Fields("Prefix") = mprefix
                    If gEntrymode = "Add" Then
                        .Fields("Srl") = msrl
                    Else
                        .Fields("Srl") = txtSrl.text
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
                    .Fields("ExciseAs") = xexciseas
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
                    '.Fields("Excise000100012") = Val(txtshscess.text)
                    '.Fields("Excise000100013") = Val(txtcess.text)
                    .Update
                End If
            Next
        .Close
        End With
    End If
    
    If gCompany <> "SURAJ" Then
        FrmSalesChallanAddon.SaveData gYearcode, "OC", gSubtype, gType, mprefix, txtSrl.text, GetTouchValue, MMddYY(txtDocDate.mDocDate)
    Else
        
    
    End If
    
    CnnDatabase.CommitTrans
    
    Grid.Rows = 1
    Grid.Rows = 2
    Grid.FixedRows = 1
    TxtOrdNumber.text = ""
    CmbParty.Enabled = True

    If gEntrymode = "Add" Then
        TextBoxBlank Me
    Else
        Unload Me
    End If
    
End Function

Private Sub Form_Activate()
    formcenter Me
End Sub
Private Sub Form_Load()
    mTempItemAddon = TempFileCreate("Addon@D", "")
    FrmSalesChallanAddon.mTempItemAddon = mTempItemAddon
    FrmSalesChallanAddon.msubtype = gSubtype
    FrmSalesChallanAddon.mtype = gType
    FrmAddon.msubtype = gSubtype
    FrmAddon.mtype = gType
    FrmAddon.SetData
    
    Entrymode = "Add"
    Call comboboxaddfromdata(CmbParty, "Select Name from Master Where flag='L' and BaseGr in ('D','U') order by name", "")
    'Call comboboxaddfromdata(cmbType, "select code+' '+name from doctypes where subtype='OC' and branch='" + gBranch + "' and left(code,1)<>'%'", "")
    Call comboboxaddfromdata(cmbType, "Select Code+' '+ Name from Doctypes Where Subtype='OC' And Code = '" + gType + "' and Branch='" + gBranch + "' and left(Code,1)<>'%'", "")
    txtboxtextblank Me
    txtDocDate.getdate Date
    gridsetting
    mprefix = "        "
    If cmbType.ListCount > 0 Then cmbType.ListIndex = 0
    If gEntrymode <> "Add" Then GetDataEdit
    If gCompany = "SURAJ" Then FrameWorkOrder.Visible = True
End Sub

Private Sub Grid_DblClick()
    mRow = Grid.RowSel
    mCol = Grid.ColSel
    If mCol = 10 Or mCol = 11 Then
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
    If TxtBatch.text <> "" Then
        mBatch = Mid(Trim(TxtBatch.text), 2, Len(Trim(TxtBatch.text)))
        Dim rsBatch As New ADODB.Recordset
        'mBatchQty = Val(FindValue("select sum(qty) from stock where code='" + mItemCode + "' and Batch='" + mBatch + "' and Store='" + mStore + "' And NotInStock=0 and WoNumber='" + mWONumber + "'"))
        'mBatchQty2 = Val(FindValue("select sum(qty2) from stock where code='" + mItemCode + "' and Batch='" + mBatch + "' and Store='" + mStore + "' And NotInStock=0 and WoNumber='" + mWONumber + "'"))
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
                mOA = FindValue("Select Distinct WoParent From WorkOrder Where Yearcode+Type+Prefix+srl = '" + rsBatch!Wonumber + "'")
                .TextMatrix(mRow, 9) = mOA
            End With
        End If
        rsBatch.Close
    End If
    End If
    TxtBatch.text = ""
    QtyCalc
End Sub
Private Sub TxtBatch_DblClick()
    With frmpickdata
         TxtBatch.text = ""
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
    OpenRsView rstrtype, "DocTypes", " code+' '+name='" + cmbType.text + "' And Branch='" + gBranch + "'", ""
    If rstrtype.EOF = False Then
        mStore = rstrtype!DefaultStore
    End If
    rstrtype.Close
End Function
Private Function gridsetting()
    With Grid
        .Rows = 2
        .Cols = 23
        .TextMatrix(0, 1) = "Sno."
        .TextMatrix(0, 2) = "Code"
        .TextMatrix(0, 3) = "Batch No."
        .TextMatrix(0, 4) = "Qty."
        .TextMatrix(0, 5) = "Wt"
        .TextMatrix(0, 6) = "Qty2"
        .TextMatrix(0, 7) = "Exp. Date"
        .TextMatrix(0, 8) = "Mfg.Date"
        .TextMatrix(0, 9) = "OrdNumber"
        .TextMatrix(0, 10) = "Narr"
        .TextMatrix(0, 11) = "Rate"
        .TextMatrix(0, 12) = "DiscAmt"
        .TextMatrix(0, 13) = "Disc"
        .TextMatrix(0, 14) = "PerUnit"
        .TextMatrix(0, 15) = "TaxCode"
        .TextMatrix(0, 16) = "Unit"
        .TextMatrix(0, 17) = "Unit2"
        .TextMatrix(0, 20) = "Allocation"
        .TextMatrix(0, 21) = "Workorder No."
        .TextMatrix(0, 22) = "Order No."
        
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
        .ColWidth(18) = 0
        .ColWidth(19) = 0
        .ColWidth(20) = 2000
        
        .FixedRows = 1
    End With
End Function
Private Function QtyCalc()
    mQty = 0
    mqty2 = 0
    For i = 1 To Grid.Rows - 1
        mQty = mQty + Val(Grid.TextMatrix(i, 4))
        mqty2 = mqty2 + Val(Grid.TextMatrix(i, 6))
    Next
    txtchlnqty.text = mQty
    txtChlnQty2.text = mqty2
End Function
Private Sub TxtOrdNumber_DblClick()
    mPartyCode = FindValue("select code from Master where name='" + CmbParty.text + "' and Flag='L'")
    For i = 0 To ListParty.ListCount - 1
        If ListParty.Selected(i) = True Then
            ListParty.ListIndex = i
            mCode = FindValue("Select Code From Master Where Name =  '" + ListParty.text + "'")
            mName = mName + mCode
        End If
    Next
    
    mName = mName + mPartyCode
    
    If mName = "" Then Exit Sub
    CmbParty.Enabled = False
    With frmpickdata
        .mRepCode = "PICKDATA - ORDER"
        .mRepStr = " from OrdersStk as a" & _
            " inner join itemmaster on itemmaster.code=a.code" & _
            " where Charindex(a.Party,'" + mName + "')<>0 and a.subtype='OS' and a.Pending>0 " & _
            " order by a.docdate,a.type,a.srl"
        .LblHeading.Caption = "Pick from Orders"
        .mMultiSelect = True
        .Tag = "SOrder"
        .Show vbModal
        If .Tag <> "" Then
    '        cmdSelectAll.Visible = True
            TxtOrdNumber.text = .Tag
            'OpenRsView rsFind, "OrdersStk", "YearCode='" + Left(TxtOrdNumber.text, 11) + "' And Type='" + Mid(TxtOrdNumber.text, 12, 3) + "' and Prefix='" + Mid(TxtOrdNumber.text, 15, 8) + "' And Sno='" + Mid(TxtOrdNumber.text, 23, 5) + "' And Srl='" + Right(TxtOrdNumber.text, 6) + "'"
            mOrdNumber = ""
            mOrdNumber = Mid(.Tag, 1, Len(.Tag))
            'OpenRsView rsFind, "OrdersStk", "Yearcode+Type+Prefix+Sno+srl in (" + mOrdNumber + ")"
            'If rsFind.EOF = False Then
            'rsFind.MoveFirst
            'Do While rsFind.EOF = False
                    'txtordqty.text = txtrsFind!Qty
                    'mRate = rsFind!Rate
                    'mDiscAmt = rsFind!DiscAmt
                    'mDiscPer = rsFind!Disc
                    'mSalesMan = rsFind!SalesMan
                    'mBroker = rsFind!Broker
                    'mPerUnit = rsFind!PerUnit
                    'mItemCode = rsFind!Code
                    'mTaxCode = rsFind!TaxCode
                    'mOrdDate = rsFind!Docdate
                    'rsFind.MoveNext
            'Loop
            'End If
            'rsFind.Close
            
            'txtitem.text = FindValue("select name from itemmaster where code='" + mItemCode + "'")
            
            mWONumber = ""
            'OpenRsView rsFind, "WorkOrder", "WOParent='" + TxtOrdNumber.text + "'", , "WOParent,YearCode,Type,Prefix,Srl"
            OpenRsView rsFind, "WorkOrder", "WOParent in (" + mOrdNumber + ")", , "WOParent,YearCode,Type,Prefix,Srl"
            If rsFind.EOF = False Then
                rsFind.MoveFirst
                Do While rsFind.EOF = False
                    mWONumber = mWONumber + "'" + rsFind!Yearcode + rsFind!Type + rsFind!Prefix + rsFind!srl + "',"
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
        ComboDataSelect cmbType, FindValue("select IsNull(Code+' '+Name,'') from DocTypes where Code='" + gType + "' and Branch='" + gBranch + "'")
        ComboDataSelect CmbParty, FindValue("Select IsNull(Name,'') from Master where Code='" + rsData!Party + "'")
        CmbParty.Enabled = False
        cmbType.Enabled = False
        txtSrl.text = rsData!srl
        txtDocDate.getdate rsData!Docdate
        mtype = rsData!Type
        mprefix = rsData!Prefix
        msrl = rsData!srl
        
        Do While rsData.EOF = False
            If InStr(TxtOrdNumber.text, rsData!OrdNumber) = 0 Then
                TxtOrdNumber.text = TxtOrdNumber.text + rsData!OrdNumber + ","
            End If
            If InStr(txtWONumber.text, rsData!Wonumber) = 0 Then
                txtWONumber.text = txtWONumber.text + rsData!Wonumber + ","
            End If
            Grid.AddItem "" + vbTab _
                & CStr(Val(rsData!sno)) + vbTab _
                & rsData!Code + vbTab _
                & rsData!Batch + vbTab _
                & CStr(Abs(rsData!Qty)) + vbTab _
                & CStr(rsData!wt) + vbTab _
                & CStr(Abs(rsData!Qty2)) + vbTab _
                & Format(rsData!ExpDate, "DD/MM/YYYY") + vbTab _
                & Format(rsData!mfgdate, "DD/MM/YYYY") + vbTab _
                & rsData!OrdNumber + vbTab _
                & rsData!Narr + vbTab _
                & CStr(rsData!Rate) + vbTab _
                & CStr(rsData!DiscAmt) + vbTab _
                & CStr(rsData!Disc) + vbTab _
                & rsData!PerUnit + vbTab _
                & rsData!TaxCode
        rsData.MoveNext
        Loop
    End If
    rsData.Close
    
    CnnDatabase.Execute "Insert into " + mTempItemAddon + " Select * From Addon@D where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And Type='" + gType + "' And Prefix='" + gPrefix + "' And Srl='" + gSrl + "'"
    
    If gEntrymode = "Delete" Then
        cmdSave.Caption = "Delete"
        Grid.Enabled = False
    End If
    
    If FindValue("Select IsNull(Type+Srl,'') from Stock where Branch='" + gBranch + "' and Left(ChlnNumber,22)='" + gYearcode + gType + gPrefix + "' and SubString(ChlnNumber,28,6)='" + gSrl + "'") <> "" Then
        cmdSave.Caption = "View"
        cmdSave.Enabled = False
        
        cmdProdAdd.Enabled = False
        cmdProdDelete.Enabled = False
        cmdProdEdit.Enabled = False
        Grid.Enabled = False
    End If
    
End Sub
Private Sub DeleteTransaction()
    With CnnDatabase
        .BeginTrans
        .Execute "Delete from Sales where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        .Execute "Delete from Stock where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        .Execute "Delete from AddonOC where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        .Execute "Delete from Addon@D where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        '.Execute "Update OrdersStk set Pending=Qty-IsNull((Select sum(Qty) from Stock where OrdNumber='" + TxtOrdNumber.text + "'),0) " _
        '    & "where YearCode='" + Left(TxtOrdNumber.text, 11) + "' And Type='" + Mid(TxtOrdNumber.text, 12, 3) + "' and Prefix='" + Mid(TxtOrdNumber.text, 15, 8) + "' And Sno='" + Mid(TxtOrdNumber.text, 23, 5) + "' And Srl='" + Right(TxtOrdNumber.text, 6) + "'"
        Dim mUpdate As New ADODB.Recordset
        Dim m1 As New ADODB.Recordset
        
        OpenRsChange mUpdate, "Stock", "OrdNumber in ('" + TxtOrdNumber.text + "') and SubType = '" + gSubtype + "' Group By OrdNumber ", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
        If mUpdate.EOF = False Then
          mUpdate.MoveFirst
          Do While mUpdate.EOF <> True
                Dim Oqty As String
                Oqty = Val(mUpdate!Qty)
                CnnDatabase.Execute "Update OrdersStk Set Pending= Pending - " + Oqty + " Where Yearcode+Type+PRefix+Sno+srl = '" + mUpdate!OrdNumber + "'"
                mUpdate.MoveNext
          Loop
        End If
    mUpdate.Close
        
    .CommitTrans
    End With
    cmdexit_Click
End Sub
Private Sub txtValue_Change()
      Grid.TextMatrix(mRow, mCol) = txtValue.text
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtValue.Visible = False
    End If
End Sub
Private Sub txtWonumber_DblClick()
    'Raw Material Issue Type = Set Chalallan's DocTypes.AssType
    'Finish Material Receive In = Set Chalallan's DocTypes.AssType
    
    mPartyCode = FindValue("select code from Master where name='" + CmbParty.text + "' and Flag='L'")
    If BlankStringValidation(mPartyCode, "Party") = False Then Exit Sub
    
    With frmpickdata
        .Tag = "ChildWorkOrder"
        .mPartyCode = mPartyCode
        '.mMultiSelect = False
        .mMultiSelect = True
        .Show vbModal
        If .Tag <> "" Then
            Dim mRMItem As String, mRMIssueType As String, mFinalStore As String, mFinishType As String, mFinishCode As String
            Dim mWType As String, mWYearCode As String, mWPrefix As String, mWSrl As String, mSno As String, rsData As New ADODB.Recordset
            txtWONumber.text = .Tag
            '00101042012WRK
            'mWYearCode = Left(txtWonumber.text, 11)
            mWType = Mid(txtWONumber.text, 12, 3)
            'mWPrefix = Mid(txtWonumber.text, 15, 8)
            'mWSrl = Mid(txtWonumber.text, 23)
            
           'mOrganiser = FindData("WorkOrder", "Organiser", "YearCode='" + mWYearCode + "' and Type='" + mWType + "' and Prefix='" + mWPrefix + "' and Srl='" + mWSrl + "'")
            mOrganiser = FindData("WorkOrder", "Organiser", "YearCode+Type+Prefix+Srl in (" + txtWONumber.text + ")")
            mPlanningCopy = ""
            'OpenRsView rsData, "WorkOrder", "YearCode='" + mWYearCode + "' and Type='" + mWType + "' and Prefix='" + mWPrefix + "' and Srl='" + mWSrl + "' and Organiser='" + mOrganiser + "'", , "YearCode+Type+Prefix+Srl as DocNo"
            OpenRsView rsData, "WorkOrder", "YearCode+Type+Prefix+Srl in (" + txtWONumber.text + ") and Organiser='" + mOrganiser + "'", , "YearCode+Type+Prefix+Srl as DocNo"
            If rsData.EOF = False Then
                rsData.MoveFirst
                Do While rsData.EOF = False
                    mPlanningCopy = rsData!docno + "~"
                    rsData.MoveNext
                Loop
            End If
            rsData.Close
            
            mRMIssueType = FindValue("Select IsNull(AssType,'') from DocTypes where Code='" + Left(cmbType.text, 3) + "' and Branch='" + gBranch + "'")
            
            'mRMItem = FindValue("Select IsNull(Code,'') from WorkOrderStk where Type='" + mWType + "' and Prefix='" + mWPrefix + "' and Srl='" + mWSrl + "' and YearCode='" + mWYearCode + "'")
            mRMItem = FindValue("Select IsNull(Code,'') from WorkOrderStk where YearCode+Type+Prefix+Srl in (" + txtWONumber.text + ")")
            'mFinishCode = FindValue("Select IsNull(Code,'') from WorkOrder where Type='" + mWType + "' and Prefix='" + mWPrefix + "' and Srl='" + mWSrl + "' and YearCode='" + mWYearCode + "'")
            mFinishCode = FindValue("Select IsNull(Code,'') from WorkOrder where YearCode+Type+Prefix+Srl in (" + txtWONumber.text + ")")
            mFinalStore = FindValue("Select IsNull(DefaultStore,'') from DocTypes where Code='" + Left(cmbType.text, 3) + "' and Branch='" + gBranch + "'")
            'mFinishType = FindValue("Select IsNull(AssType,'') from DocTypes where Code='" + mWType + "' and Branch='" + gBranch + "'")
            mWType = Mid(.Tag, 13, 3)
            mFinishType = FindValue("Select IsNull(AssType,'') from DocTypes where Code='" + mWType + "' and Branch='" + gBranch + "'")
            
            txtWONumber.text = .Tag
            'txtRMIssue.text = FindValue("Select IsNull(Sum(Qty*-1),0) as mVal from Stock where WONumber='" + txtWONumber.text + "' and Code='" + mRMItem + "' and Type='" + mRMIssueType + "' and Qty<0")
            'txtMfg.text = FindValue("Select IsNull(Sum(Qty),0) as mVal from Stock where WONumber='" + txtWONumber.text + "' and Code='" + mFinishCode + "' and Store='" + mFinalStore + "' and Qty>0")
            'txtWastage.text = FindValue("Select IsNull(Sum(Qty),0) as mVal from Stock where WONumber='" + txtWONumber.text + "' and Qty>0 and WasteFlag='W'")
            'txtRMIssue.text = FindValue("Select IsNull(Sum(Qty*-1),0) as mVal from Stock where CharIndex(WONumber,'" + mPlanningCopy + "')<>0 and Code='" + mRMItem + "' and Type='" + mRMIssueType + "' and Len(WONumber)>10 and Qty<0")
            txtRMIssue.text = FindValue("Select IsNull(Sum(Qty*-1),0) as mVal from Stock where WONumber in (" + txtWONumber.text + ") and Code='" + mRMItem + "' and Type='" + mRMIssueType + "' and Len(WONumber)>10 and Qty<0")
            'txtMfg.text = FindValue("Select IsNull(Sum(Qty),0) as mVal from Stock where CharIndex(WONumber,'" + mPlanningCopy + "')<>0 and Code='" + mFinishCode + "' and Store='" + mFinalStore + "' and Len(WONumber)>10 and Qty>0")
            txtMfg.text = FindValue("Select IsNull(Sum(Qty),0) as mVal from Stock where Wonumber in (" + txtWONumber.text + ") and Code='" + mFinishCode + "' and Store='" + mFinalStore + "' and Len(WONumber)>10 and Qty>0 And Type ='" + mFinishType + "'")
            'txtWastage.text = FindValue("Select IsNull(Sum(Qty),0) as mVal from Stock where CharIndex(WONumber,'" + mPlanningCopy + "')<>0 and Qty>0 and WasteFlag='W' and Len(WONumber)>10 ")
            txtWastage.text = FindValue("Select IsNull(Sum(Qty),0) as mVal from Stock where WONumber in (" + txtWONumber.text + ") and Qty>0 and WasteFlag='W' and Len(WONumber)>10 ")
            
            'txtWOOrderNo.text = FindValue("Select IsNull(WOParent ,'') from WorkOrder where YearCode='" + mWYearCode + "' and Type='" + mWType + "' and Prefix='" + mWPrefix + "' and Srl='" + mWSrl + "'")
            txtWOOrderNo.text = FindValue("Select Top 1 isnull(WoParent,'') From Workorder Where  Yearcode+Type+Prefix+Srl = (Select Top 1 IsNull(WOParent,'') from Workorder a where YearCode+Type+Prefix+Srl in (" + txtWONumber.text + "))")
            mRate = FindValue("Select IsNull(Rate,0) From Ordersstk Where Yearcode = Left('" + txtWOOrderNo.text + "',11) And Type = substring('" + txtWOOrderNo.text + "',12,3) ANd Prefix = substring('" + txtWOOrderNo.text + "',15,8) And Sno = substring('" + txtWOOrderNo.text + "',23,5) And Srl = Right('" + txtWOOrderNo.text + "',6)")
                    
            
            If txtWOOrderNo.text <> "" Then txtWOOrderDate.text = FindValue("Select Top 1 IsNull(DocDate,'') from OrdersStk where YearCode='" + Left(txtWOOrderNo.text, 11) + "' and Type='" + Mid(txtWOOrderNo.text, 12, 3) + "' and Prefix='" + Mid(txtWOOrderNo.text, 15, 8) + "' and Sno='" + Mid(txtWOOrderNo.text, 23, 5) + "' and Srl='" + Mid(txtWOOrderNo.text, 28) + "'")
            
            If txtWONumber.text <> "" Then
            'If Val(txtRMIssue.text) <> (Val(txtMfg.text) + Val(txtWastage.text)) And Val(txtRMIssue.text) <> 0 Then
                OpenRsView rsData, "", , "Select * from Stock where CharIndex(WONumber,'" + mPlanningCopy + "')<>0 and Len(WONumber)>10 and Code='" + mFinishCode + "' and Type='" + mFinishType + "' and Store='" + mFinalStore + "' and Qty>0 and YearCode='" + gYearcode + "'"
                If rsData.EOF = False Then
                    If Grid.Rows > 1 Then
                        If Grid.TextMatrix(1, 2) = "" Then
                            Grid.Rows = 1
                        End If
                    End If
                    
                    mSno = Grid.Rows - 1
                    
                    rsData.MoveFirst
                    Do While rsData.EOF = False
                        mSno = GetSnoIncrease(mSno, 5)
                        Grid.AddItem "" + vbTab _
                            & CStr(mSno) + vbTab _
                            & rsData!Code + vbTab _
                            & rsData!Batch + vbTab _
                            & CStr(Abs(rsData!Qty)) + vbTab _
                            & CStr(rsData!wt) + vbTab _
                            & CStr(Abs(rsData!Qty2)) + vbTab _
                            & Format(rsData!ExpDate, "DD/MM/YYYY") + vbTab _
                            & Format(rsData!mfgdate, "DD/MM/YYYY") + vbTab _
                            & rsData!OrdNumber + vbTab _
                            & rsData!Narr + vbTab _
                            & CStr(mRate) + vbTab _
                            & CStr(rsData!DiscAmt) + vbTab _
                            & CStr(rsData!Disc) + vbTab _
                            & rsData!PerUnit + vbTab _
                            & rsData!TaxCode + vbTab _
                            & rsData!Unit + vbTab _
                            & rsData!unit2 + vbTab _
                            & "" + vbTab _
                            & "" + vbTab _
                            & "" + vbTab _
                            & rsData!Wonumber + vbTab _
                            & txtWOOrderNo.text
                        
                        Grid.TextMatrix(Grid.Rows - 1, 20) = ""
                        For i = 0 To rsData.Fields.Count - 1
                            If Left(UCase(rsData.Fields(i).Name), 1) = "X" Then
                                Grid.TextMatrix(Grid.Rows - 1, 20) = Grid.TextMatrix(Grid.Rows - 1, 20) + rsData.Fields(i).Name + "~" + rsData.Fields(i).Value + "^"
                            End If
                        Next
                        rsData.MoveNext
                    Loop
                End If
                rsData.Close
            Else
                MsgBox "RM Issue should be match with Mfg+Wastage", vbOKOnly + vbInformation
            End If
        End If
    End With
    FrmAddon.PickData
    Unload frmpickdata
    QtyCalc
    If Grid.Rows <= 1 Then Grid.Rows = 2
    Grid.FixedRows = 1
End Sub

