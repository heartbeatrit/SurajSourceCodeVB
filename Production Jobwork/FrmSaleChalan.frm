VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmSaleChalan 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9555
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13215
   ControlBox      =   0   'False
   Icon            =   "FrmSaleChalan.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9555
   ScaleWidth      =   13215
   Begin VB.ComboBox CmbDelyAdd 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   9720
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1080
      Width           =   3375
   End
   Begin VB.ComboBox CmbAltAdd 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   5280
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1080
      Width           =   3255
   End
   Begin VB.TextBox txtamt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   6840
      TabIndex        =   41
      Top             =   8520
      Width           =   1695
   End
   Begin SSLProd.docno docno 
      Height          =   2175
      Left            =   4320
      TabIndex        =   39
      Top             =   4440
      Visible         =   0   'False
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   3836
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
      Left            =   2160
      List            =   "FrmSaleChalan.frx":0016
      TabIndex        =   1
      Top             =   2160
      Width           =   1575
   End
   Begin VB.TextBox txtChlnQty2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   11760
      Locked          =   -1  'True
      TabIndex        =   37
      Top             =   8520
      Width           =   1335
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
      Left            =   2880
      TabIndex        =   36
      Top             =   8520
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   15
      Left            =   2760
      TabIndex        =   33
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
      Left            =   840
      Style           =   2  'Dropdown List
      TabIndex        =   32
      Top             =   600
      Width           =   2895
   End
   Begin VB.TextBox txtordqty 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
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
      Left            =   4320
      TabIndex        =   31
      Top             =   8520
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtchlnqty 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   10320
      TabIndex        =   30
      Top             =   8520
      Width           =   1335
   End
   Begin VB.CommandButton cmdProdAdd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Add New"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   8520
      Width           =   975
   End
   Begin VB.TextBox txtitem 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1800
      TabIndex        =   26
      Top             =   9840
      Visible         =   0   'False
      Width           =   6975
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
      Left            =   5280
      TabIndex        =   6
      Top             =   2700
      Width           =   3255
   End
   Begin VB.CommandButton cmdProdDelete 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Delete"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1935
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   8520
      Width           =   855
   End
   Begin VB.CommandButton cmdProdEdit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Edit"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1080
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   8520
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
      Left            =   10080
      TabIndex        =   7
      Top             =   2700
      Width           =   3015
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
      Left            =   5280
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   600
      Width           =   7815
   End
   Begin VB.TextBox txtSrl 
      Appearance      =   0  'Flat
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
      Left            =   2160
      TabIndex        =   23
      Top             =   1200
      Width           =   1575
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   5175
      Left            =   120
      TabIndex        =   16
      Top             =   3120
      Width           =   12975
      _ExtentX        =   22886
      _ExtentY        =   9128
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
      ForeColor       =   &H80000008&
      Height          =   500
      Left            =   0
      TabIndex        =   10
      Top             =   9060
      Width           =   13215
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   9840
         TabIndex        =   11
         Top             =   15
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
         ContainerID     =   66582
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12045
         TabIndex        =   12
         Top             =   15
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
         ContainerID     =   66582
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   10920
         TabIndex        =   9
         Top             =   15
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
         ContainerID     =   66582
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   10800
         TabIndex        =   13
         Top             =   10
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
         ContainerID     =   66582
      End
      Begin XButtons.XButton cmdaddon 
         Height          =   465
         Left            =   40
         TabIndex        =   8
         Top             =   15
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
         ContainerID     =   66582
      End
      Begin VB.Shape Shape2 
         Height          =   495
         Left            =   0
         Top             =   0
         Width           =   13215
      End
   End
   Begin XButtons.XButton cmdexit 
      Height          =   405
      Left            =   12780
      TabIndex        =   14
      Top             =   40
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
      ContainerID     =   1835504
   End
   Begin SSLProd.datecontrol txtDocDate 
      Height          =   315
      Left            =   2160
      TabIndex        =   0
      Top             =   1700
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
      Height          =   1020
      Left            =   5280
      MousePointer    =   1  'Arrow
      OLEDragMode     =   1  'Automatic
      Style           =   1  'Checkbox
      TabIndex        =   5
      Top             =   1560
      Visible         =   0   'False
      Width           =   7815
   End
   Begin VB.Label Label13 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "/"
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
      Left            =   2625
      TabIndex        =   47
      Top             =   2700
      Width           =   105
   End
   Begin VB.Label LblEntryMode 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "EntryMode"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   11400
      TabIndex        =   46
      Top             =   120
      Width           =   900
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
      Left            =   2760
      TabIndex        =   45
      Top             =   2700
      Width           =   420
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
      Left            =   2160
      TabIndex        =   44
      Top             =   2700
      Width           =   330
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Dely. Add."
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
      Left            =   8640
      TabIndex        =   43
      Top             =   1080
      Width           =   1095
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Billing Add."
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
      Left            =   4080
      TabIndex        =   42
      Top             =   1080
      Width           =   1695
   End
   Begin VB.Line Line1 
      X1              =   3840
      X2              =   3840
      Y1              =   480
      Y2              =   3120
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Net Amt."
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
      Left            =   5880
      TabIndex        =   40
      Top             =   8520
      Width           =   975
   End
   Begin VB.Label LBLExcise 
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Per"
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
      TabIndex        =   38
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Shape Shape3 
      Height          =   615
      Left            =   0
      Top             =   8400
      Width           =   13215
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
      Left            =   120
      TabIndex        =   35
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
      Height          =   735
      Left            =   4080
      TabIndex        =   34
      Top             =   1545
      Visible         =   0   'False
      Width           =   1095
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
      Left            =   8880
      TabIndex        =   29
      Top             =   8520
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
      Left            =   2160
      TabIndex        =   28
      Top             =   8520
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
      Left            =   9000
      TabIndex        =   22
      Top             =   2700
      Width           =   1095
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
      TabIndex        =   21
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
      Left            =   4080
      TabIndex        =   20
      Top             =   2700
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
      Left            =   4080
      TabIndex        =   19
      Top             =   600
      Width           =   1335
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
      Left            =   120
      TabIndex        =   18
      Top             =   1700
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
      Left            =   120
      TabIndex        =   17
      Top             =   1200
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
      TabIndex        =   15
      Top             =   60
      Width           =   5415
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   13335
   End
End
Attribute VB_Name = "FrmSaleChalan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mRateon As String, mWoCOde As String, mAltAdd As String, mDelyAdd As String
    Public mCurrName As String, mCurrRate As String, mCRate As String
    Dim mTempItemAddon As String, a As String
    Dim wt As String, abc As String, mCode As String, mName As String, mOrdNumber As String
    Dim rsFind As New ADODB.Recordset
    Dim rsFind1 As New ADODB.Recordset
    Dim rsFind2 As New ADODB.Recordset
    Dim mVatCode As String, mPartyCode As String, mItemCode As String
    Dim mRate As Currency, mDiscPer As Currency, mDiscAmt As Currency
    Dim mPerUnit As String, mStore As String, mSalesMan As String, mBroker As String
    Dim mRow As Integer, EntryMode As String
    Dim mprefix As String, mtype As String, msrl As String, mYearCode As String
    Dim msqlstr As String, i As Integer, mOrdDate As String
    Dim mQty As Currency, mqty2 As Currency, mNetAmt As Currency, mTotAmt As Currency
    Dim mTaxCode As String, mTaxAmt As Currency, mAddTax As Currency
    Dim mTaxable As Currency, mPct As Currency, mWONumber As String
    Dim mCol As Integer, nOrd As String

Private Sub cmbParty_Click()
    ListParty.Visible = False
    lblPartyList.Visible = False
End Sub

Private Sub CmbParty_LostFocus()
    Dim PartyCode As String, nPCode As String
    ListParty.Clear
    
    ' add by pankaj for address selection ad delivery challan on 9-4-13
    nPCode = FindValue("Select Code From Master Where Name = '" + cmbParty.text + "'")
    Call comboboxaddfromdata(CmbAltAdd, "Select Cast(SNo as Varchar) +', '+ isnull(Adrl1,'') +', '+ Isnull(Adrl2,'')+', '+Isnull(Areamaster.Name,'') from Address Left outer join areamaster on Address.Area = Areamaster.code Where Address.Code = '" + nPCode + "' ", "")
    Call comboboxaddfromdata(CmbDelyAdd, "Select Cast(SNo as Varchar) +', '+ isnull(Adrl1,'') +', '+ Isnull(Adrl2,'')+', '+Isnull(Areamaster.Name,'') from Address Left outer join areamaster on Address.Area = Areamaster.code Where Address.Code = '" + nPCode + "' ", "")
    
    If gKnack = True Then
        PartyCode = FindValue("Select HeadCode From Master Where Name = '" + cmbParty.text + "'")
        ListParty.Visible = True
        lblPartyList.Visible = True
        If PartyCode <> "" Then
            msqlstr = "Select Code,Name From Master  "
            msqlstr = msqlstr + " Where Code = '" + PartyCode + "' Order By Name"
        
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

    Else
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
    End If
End Sub

Private Sub cmbType_Click()
    DefVarType
End Sub
Private Sub cmdcancel_Click()
    cmbParty.Enabled = True
    TxtOrdNumber.text = ""
    txtbatch.text = ""
    Grid.Rows = 2
    Grid.FixedRows = 1
    Dim a As Integer
    For a = 1 To Grid.Cols - 1
        Grid.TextMatrix(1, a) = ""
    Next
    mName = ""
    LblCurrName.Caption = "INR"
    LblCurrRate.Caption = "1.00"
End Sub

Private Sub cmdexit_Click()
    Unload frmmain
End Sub

Private Sub cmdProdDelete_Click()
On Error Resume Next
    Grid.RemoveItem Grid.RowSel
    QtyCalc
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

Private Sub cmdSave_Click()
       
    If UCase(gEntrymode) = "DELETE" Then
        DeleteTransaction
        Exit Sub
    End If
    
    mtype = Mid(cmbType.text, 1, 3)
    gType = mtype
    
    If cmbParty.text = "" Then
        MsgBox "Dear " + gUser + ", No Party selected", vbOKOnly + vbInformation
        cmbParty.SetFocus
        Exit Sub
    End If
    If CmbExcise.text = "" Then
        MsgBox "Dear " + gUser + ", Excise per not selected", vbOKOnly + vbInformation
        CmbExcise.SetFocus
        Exit Sub
    End If
    
    If TxtOrdNumber.text = "" Then
        MsgBox "No Order selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If gEntrymode = "ADD" Then
        If Grid.Rows < 2 Then
            MsgBox "No Batch entered", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    If cmbType.text = "" Then
        MsgBox "No Tr.Type selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    
    'gYearcode = "0010104" + Format(txtDocDate.mDocDate, "yyyy")
    
  '  If UCase(EntryMode) = "ADD" Then
   '     txtSrl.text = FindDocno("Select isnull(max(srl),'') as srl from stock where yearcode='" + gYearcode + "' and Branch='" + gBranch + "' And  type='" + gType + "' and prefix='" + mprefix + "'")
   '     SaveData
   ' End If
    'SaveData
    
    If UCase(gEntrymode) = "ADD" Then
        If Grid.text = "" Then
            MsgBox "Dear " + gUser + ", No Batch Selected", vbOKOnly + vbInformation
            Grid.Rows = 2
            Grid.FixedRows = 1
        'Else
            'Dim chkstock As String, chkqty As String, temp As String, chkcode As String
            'Dim Tmpqty1 As String, Tmpqty2 As String, Tmpqty3 As String, Tmpqty4 As String


            'If chkcode = "" Then
                'chkcode = Grid.TextMatrix(1, 2)
                'For i = 1 To Grid.Rows - 2
                    'If chkcode <> Grid.TextMatrix(i, 2) Then
                        'Tmpqty1 = Val(temp)
       '                 'chkcode = Grid.TextMatrix(i, 2)
       '                 'temp = ""
       '                 chkqty = Val(Grid.TextMatrix(i, 4))
       '                 temp = Val(temp) + Val(chkqty)
       '                 chkqty = ""
       '             Else
       '                 chkqty = Val(Grid.TextMatrix(i, 4))
       '                 temp = Val(temp) + Val(chkqty)
       '                 chkqty = ""
       '             End If
       '         Next
       '     End If
       '         If Tmpqty1 <> "" Then
       '             chkstock = FindValue("Select sum(qty) from Stock Where Code = '" + chkcode + "' and Store='100036'")
        '            If Val(chkstock) - Val(Tmpqty1) < 0 Then
        ''                MsgBox "Dear " + gUser + ", Stock Goes Nagative In Code " + chkcode, vbOKOnly + vbInformation
        '            End If
        '        ElseIf Tmpqty2 <> "" Then
        '            chkstock = FindValue("Select sum(qty) from Stock Where Code = '" + chkcode + "' and Store='100036'")
        '            If Val(chkstock) - Val(Tmpqty2) < 0 Then
        '                MsgBox "Dear " + gUser + ", Stock Goes Nagative In Code " + chkcode, vbOKOnly + vbInformation
        '            End If
        '        ElseIf Tmpqty3 <> "" Then
        '            chkstock = FindValue("Select sum(qty) from Stock Where Code = '" + chkcode + "' and Store='100036'")
        '            If Val(chkstock) - Val(Tmpqty3) < 0 Then
        '                MsgBox "Dear " + gUser + ", Stock Goes Nagative In Code " + chkcode, vbOKOnly + vbInformation
        '            End If
        '        ElseIf Tmpqty4 <> "" Then
        '            chkstock = FindValue("Select sum(qty) from Stock Where Code = '" + chkcode + "' and Store='100036'")
        '            If Val(chkstock) - Val(Tmpqty) < 0 Then
        '                MsgBox "Dear " + gUser + ", Stock Goes Nagative In Code " + chkcode, vbOKOnly + vbInformation
        '            End If
        '        End If
            Else
                    docno.mtype = mtype
                    docno.getdefaultvar
                    Call docno.getdocno(txtDocDate.mDocDate, mtype, "lastserial")
                    msrl = docno.msrl
                    txtsrl.text = msrl
                    If docno.mvauto = "N" Then
                        docno.Top = (FrmSaleChalan.Height - docno.Height) / 2
                        docno.Left = (FrmSaleChalan.Width - docno.Width) / 2
                        docno.Visible = True
                    Else
                        mprefix = docno.mprefix
                        SaveData
                    End If
                End If
        
    Else
        SaveData
    End If
End Sub
Private Function SaveData()
    Dim rssales As New ADODB.Recordset
    Dim mAmt As Currency, mTouchValue As Currency, n As Integer
    
    mTouchValue = TouchValueGet
    If TxtOrdNumber.text = "" Then
        MsgBox "Dear " + gUser + ", No Order found.", vbOKOnly + vbInformation
        Exit Function
    End If
    
    Dim mOrdTolrence As String
    '00101042012SOR        00001000001
    'mOrdTolrence = FindValue("Select Isnull(Sum(Qty),0) From Ordersstk Where Yearcode+Type+Prefix+Sno+Srl in ('" + TxtOrdNumber.text + "') and Branch = '" + gBranch + "'")
        
    'If Val(txtchlnqty.text) <> Val(mOrdTolrence) Then
    '    MsgBox "Dear " + gUser + ", Order and Challan qty not matched.", vbOKOnly + vbInformation
    '    Exit Function
    'End If
       
    
    CnnDatabase.BeginTrans
    Dim mCond As String, m As Integer, mCrDays As String
    'Dim mOAQty As Integer, mOAQty2 As Integer
    
    mCond = " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + mprefix + "' and srl='" + msrl + "'"
    mPartyCode = FindValue("Select Code from Master where name='" + cmbParty.text + "' and Flag='L'")
    mCrDays = FindValue("Select CrPeriod from Address Where Code = '" + mPartyCode + "'")
    
    
    If UCase(gEntrymode) <> "ADD" Then
        DeleteData "Sales", "", mCond
        DeleteData "Stock", "", mCond
        DeleteData "StockExcise", "", mCond
        DeleteData "AddonOC", "", mCond
        DeleteData "Addon@d", "", mCond
    End If
    
    'Sales Table Append
    
    
    'Stock Table Append
    Dim mSno As String, mFirstSno As Boolean
    OpenRsAdd rssales, "Stock", ""
    With rssales
        For i = 1 To Grid.Rows - 1
            If Val(Grid.TextMatrix(i, 3)) <> 0 And Grid.TextMatrix(i, 2) <> "" Then
                .AddNew
                NullValueChange rssales
                !Yearcode = gYearcode
                !MainType = "SL"
                !SubType = "OC"
                !Type = mtype
                !Prefix = mprefix
                If UCase(gEntrymode) = "ADD" Then
                    !srl = docno.msrl
                Else
                    !srl = msrl
                End If
                !Code = Grid.TextMatrix(i, 2)
                !sno = Grid.TextMatrix(i, 1)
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
                !CurrName = LblCurrName.Caption
                !CurrRate = LblCurrRate.Caption
                !CRate = Val(Grid.TextMatrix(i, 11))
                If UCase(LblCurrName) <> "INR" Then
                    !Rate = Val(Grid.TextMatrix(i, 11)) * Val(LblCurrRate)
                Else
                    !Rate = Val(Grid.TextMatrix(i, 11))
                End If
                !Docdate = txtDocDate.mDocDate
                !Qty = Val(Grid.TextMatrix(i, 4) * -1)
                !Qty2 = Val(Grid.TextMatrix(i, 6) * -1)
                !zQty = !Qty * -1
                !rATEON = mRateon
                !Disc = Val(Grid.TextMatrix(i, 13))
                !DiscAmt = Val(Grid.TextMatrix(i, 12))
                
                Dim mBillAmt As String
                mAmt = 0
                If mRateon = "0" Then
                    If UCase(LblCurrName.Caption) <> "INR" Then
                        mAmt = Round(Abs(Val(Grid.TextMatrix(i, 4))) * Val(Grid.TextMatrix(i, 11)), 2)
                        'mAmt = (Val(!Rate) * (Round(Abs(Val(Grid.TextMatrix(i, 4))))))
                        'mAmt = (Val(!Rate) * (Round(Abs(Val(Grid.TextMatrix(i, 4))))) * Val(mCurrRate))
                        mBillAmt = Val(mBillAmt) + Val(mAmt)
                    Else
                        mAmt = Round(Abs(Val(Grid.TextMatrix(i, 4))) * Val(Grid.TextMatrix(i, 11)), 2)
                        mBillAmt = Val(mBillAmt) + Val(mAmt)
                    End If
                Else
                    If UCase(LblCurrName.Caption) <> "INR" Then
                        mAmt = Round(Abs(Val(Grid.TextMatrix(i, 6))) * Val(Grid.TextMatrix(i, 11)), 2)
                        'mAmt = (Val(!Rate) * (Round(Abs(Val(Grid.TextMatrix(i, 6))))))
                        'mAmt = (Val(!Rate) * (Round(Abs(Val(Grid.TextMatrix(i, 4))))) * Val(mCurrRate))
                        mBillAmt = Val(mBillAmt) + Val(mAmt)
                    Else
                        mAmt = Round(Abs(Val(Grid.TextMatrix(i, 6))) * Val(Grid.TextMatrix(i, 11)), 2)
                        mBillAmt = Val(mBillAmt) + Val(mAmt)
                    End If
                End If
                !Amt = (mAmt * -1)
                If CmbExcise.text = "None" Then
                    !Exciseas = 0
                Else
                    !Exciseas = 2
                End If
                !Store = mStore
                !Wonumber = FindValue("select Yearcode+type+prefix+srl from workorder where woparent='" + Grid.TextMatrix(i, 9) + "'")
                !OrdNumber = Grid.TextMatrix(i, 9)
                !notinstock = 0
                !TaxAmt = Round(mAmt * mPct / 100, 2)
                !TaxCode = Grid.TextMatrix(i, 15)
                !Taxable = mAmt
                !Branch = gBranch
                !SalesMan = mSalesMan
                !rateper = 1
                !MRP = 0
                !NewRate = Val(Grid.TextMatrix(i, 11))
                !Batch = Grid.TextMatrix(i, 3)
                !ExpDate = txtDocDate.mDocDate
                !mfgdate = txtDocDate.mDocDate
                !chlndate = txtDocDate.mDocDate
                !OrdDate = txtDocDate.mDocDate
                !Pending = Val(Grid.TextMatrix(i, 4))
                !invoiceQty = Val(Grid.TextMatrix(i, 4))
                !NewRateEntry = Val(Grid.TextMatrix(i, 11))
                !factor = 1
                '!unitrate = Val(Grid.TextMatrix(i, 3))
                !UnitRate = Val(Grid.TextMatrix(i, 11))
                '!ZQty1 = Trim(Str(!Qty))
                !ZQty1 = Val(Grid.TextMatrix(i, 4) * -1)
                !QcDone = 1
                !Authorise = "A00"
                !PerUnit = Grid.TextMatrix(i, 14)
                !Unit = Grid.TextMatrix(i, 16)
                !Unit2 = Grid.TextMatrix(i, 17)
                !TouchValue = mTouchValue
                '!DelyCode = mPartyCode
                '!BrAmtType = "FOB"
                !HWSerial = gHWSerial
                !HWSerial2 = gHWSerial2
                !Narr = Grid.TextMatrix(i, 10)
                
                'add by pankaj on 30-11-13 for allocation save
                !Xthickness = Grid.TextMatrix(i, 19)
                !xWidth = Grid.TextMatrix(i, 20)
                !xcolor = Grid.TextMatrix(i, 21)
                !xLength = Grid.TextMatrix(i, 22)
                !xGrade = Grid.TextMatrix(i, 23)
                !xguage = Grid.TextMatrix(i, 24)
                .Update
            End If
        Next
        .Close
    End With
    
     ' add by pankaj on 5-4-13 for pick Address Detials from sales order at Edit Mode
    If UCase(gEntrymode) = "EDIT" Then
        mAltAdd = ""
        mDelyAdd = ""
        mAltAdd = FindValue("Select AltAddress From Orders Where branch='" + gBranch + "' and Yearcode = Left('" + nOrd + "',11) And Type = substring('" + nOrd + "',12,3) And Prefix = substring('" + nOrd + "',15,8) And Srl = Right('" + nOrd + "',6)")
        mDelyAdd = FindValue("Select DelyAltAdd From Orders Where branch='" + gBranch + "' and Yearcode = Left('" + nOrd + "',11) And Type = substring('" + nOrd + "',12,3) And Prefix = substring('" + nOrd + "',15,8) And Srl = Right('" + nOrd + "',6)")
    End If
                   
    OpenRsAdd rssales, "Sales", ""
    With rssales
        .AddNew
        NullValueChange rssales
        !Yearcode = gYearcode
        !MainType = "SL"
        !SubType = "OC"
        !Type = mtype
        !Prefix = mprefix
        If UCase(gEntrymode) = "ADD" Then
            !srl = docno.msrl
        Else
            !srl = msrl
        End If
        '!Code = mPartyCode
        !Docdate = txtDocDate.mDocDate
        !Code = mPartyCode
        !CurrName = LblCurrName.Caption
        !CurrRate = LblCurrRate.Caption
        !Docdate = txtDocDate.mDocDate
        If UCase(LblCurrName.Caption) <> "INR" Then
            !Amt = Round(Val(mBillAmt), 3)
            !Amt1 = Round(Val(mBillAmt), 3)
            !Val1 = Round(Val(mBillAmt), 3)
        Else
            !Amt = Round(Val(mBillAmt), 0)
            !Amt1 = Round(Val(mBillAmt), 0)
            !Val1 = Round(Val(mBillAmt), 0)
        End If
        Dim mTaxPer As String, mAddTax As String, mAddTaxPer As String
        mTaxCode = Grid.TextMatrix(1, 15)
        mTaxPer = FindValue("Select PCT From TaxMaster Where Code = '" + mTaxCode + "' and Scope='S'")
        mAddTax = FindValue("Select AddTax From TaxMaster Where Code = '" + mTaxCode + "' and Scope='S'")
        
        !TaxAmt = Round(((Val(mBillAmt) * Val(mTaxPer)) / 100), 0)
        If mAddTax <> "0" Then
        mAddTaxPer = FindValue("Select AddTax From TaxMaster Where Code = '" + mTaxCode + "' and Scope='S'")
            !AddTax = Round(((Val(mBillAmt) * Val(mAddTaxPer)) / 100), 0)
        End If
        !TaxCode = mTaxCode
        !Qty = Val(Val(txtchlnqty.text) * -1)
        !Taxable = mTaxable
        !Branch = gBranch
        !SalesMan = mSalesMan
        !chlndate = txtDocDate.mDocDate
        !TouchValue = mTouchValue
        !DelyCode = mPartyCode
        !CrPeriod = IIf(mCrDays = "", 0, mCrDays)
        !AmtType = "0"
        !BrAmtType = "FOB"
        !HWSerial = gHWSerial
        !HWSerial2 = gHWSerial2
        !Party = mPartyCode
        !Qty2 = mqty2 * -1
        !Authorise = "A00"
        !AuthIds = gUser
        !EnteredBy = gUser
'        !AltAddress = mAltAdd
'        !DelyAltAdd = mDelyAdd
        !AltAddress = Left(CmbAltAdd.text, 1)
        !DelyAltAdd = Left(CmbDelyAdd.text, 1)
        .Update
    End With
    rssales.Close
   
    If CmbExcise.text = "Entry" Then
        Dim rsExcise As New ADODB.Recordset
        OpenRsAdd rsExcise, "StockExcise", ""
        With rsExcise
          For i = 1 To Grid.Rows - 1
             If Val(Grid.TextMatrix(i, 3)) <> 0 And Grid.TextMatrix(i, 2) <> "" Then
                    .AddNew
                    'NullValueCheck rsExcise
                    Call NullValueChange(rsExcise)
                    .Fields("YearCode") = gYearcode
                    .Fields("Branch") = gBranch
                    .Fields("Type") = gType
                    .Fields("Prefix") = mprefix
                    If UCase(gEntrymode) = "ADD" Then
                        .Fields("Srl") = docno.msrl
                    Else
                        .Fields("Srl") = msrl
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
                    .Fields("Rate") = !Rate = Val(Grid.TextMatrix(i, 11))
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
        'AddonOC Update
    'OpenRsView rsFind, "AddonOS", " YearCode='" + Left(TxtOrdNumber.text, 11) + "' And Type='" + Mid(TxtOrdNumber.text, 12, 3) + "' And Prefix='" + Mid(TxtOrdNumber.text, 15, 8) + "' And Srl='" + Right(TxtOrdNumber.text, 6) + "'"
    OpenRsAdd rssales, "AddonOC", ""
    With rssales
        .AddNew
        NullValueChange rssales
        !Yearcode = gYearcode
        !Type = gType
        !Prefix = mprefix
        If gEntrymode = "ADD" Then
            !srl = docno.msrl
        Else
            !srl = msrl
        End If
        !Docdate = txtDocDate.mDocDate
        
        'If rsFind.RecordCount > 0 Then
            For m = 0 To .Fields.Count - 1
                If UCase(Left(.Fields(m).Name, 1)) = "F" Then
                    For n = 0 To rsFind.Fields.Count - 1
                        If UCase(.Fields(m).Name) = UCase(rsFind.Fields(n).Name) Then
                            .Fields(m) = rsFind.Fields(n)
                        End If
                    Next
                End If
            Next
        'End If
        !TouchValue = mTouchValue
        !HWSerial = gHWSerial
        !HWSerial2 = gHWSerial2
        .Update
        .Close
    End With
    'rsFind.Close
    
    
    Dim mUpdate As New ADODB.Recordset
    Dim m1 As New ADODB.Recordset
    If UCase(gEntrymode) = "ADD" Then
        OpenRsChange mUpdate, "Stock", "OrdNumber in (" + TxtOrdNumber.text + ") and SubType = '" + gSubtype + "' and branch='" + gBranch + "' and YearCode='" + gYearcode + "' and Srl='" + docno.msrl + "' Group By OrdNumber ", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
    Else
        OpenRsChange mUpdate, "Stock", "OrdNumber in (" + TxtOrdNumber.text + ") and SubType = '" + gSubtype + "' and branch='" + gBranch + "' and YearCode='" + gYearcode + "' and Srl='" + msrl + "' Group By OrdNumber ", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
    End If
    If mUpdate.EOF = False Then
    mUpdate.MoveFirst
        Do While mUpdate.EOF <> True
            Dim Oqty As String
            Oqty = Val(mUpdate!Qty)
            CnnDatabase.Execute "Update OrdersStk Set Pending = Pending - " + Oqty + " Where Yearcode+Type+PRefix+Sno+srl = '" + mUpdate!OrdNumber + "' and Branch='" + gBranch + "'"
            mUpdate.MoveNext
        Loop
    End If
    mUpdate.Close
    
    'Stock Excise
    If UCase(gEntrymode) = "ADD" Then
        FrmSalesChallanAddon.SaveData gYearcode, "OC", gSubtype, gType, mprefix, docno.msrl, GetTouchValue, MMddYY(txtDocDate.mDocDate)
    Else
        FrmSalesChallanAddon.SaveData gYearcode, "OC", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(txtDocDate.mDocDate)
    End If
    PostSaveQuery gYearcode, gBranch, gType, gPrefix, msrl
    CnnDatabase.CommitTrans

    Grid.Rows = 1
    Grid.Rows = 2
    Grid.FixedRows = 1
    TxtOrdNumber.text = ""
    cmbParty.Enabled = True
    txtchlnqty.text = ""
    txtChlnQty2.text = ""
    LblCurrName.Caption = "INR"
    LblCurrRate.Caption = "1.00"
    cmdSave.Enabled = False
    If UCase(gEntrymode) <> "ADD" Then
        cmdexit_Click
    End If
End Function

Private Sub docno_cmdAccept()
    docno.Visible = False
    SaveData
End Sub
Private Sub docno_cmddiscard()
    docno.Visible = False
End Sub

Private Sub Form_Activate()
    formcenter Me
End Sub
Private Sub Form_Load()
    mTempItemAddon = TempFileCreate("Addon@D", "")
    FrmSalesChallanAddon.mTempItemAddon = mTempItemAddon
    FrmSalesChallanAddon.msubtype = gSubtype
    FrmSalesChallanAddon.mtype = gType
    EntryMode = "Add"
    mCurrName = ""
    mCurrRate = 0
    mCRate = 0
    lblentrymode.Caption = gEntrymode + " Mode"
    LblCurrName.Caption = "INR"
    LblCurrRate.Caption = "1.00"
    'Call comboboxaddfromdata(cmbParty, "Select name from master where flag='L' and BaseGr in ('D','U') order by name", "")
    Call comboboxaddfromdata(cmbParty, "Select name from master where flag='L' and CanSale='1' order by name", "")
    Call comboboxaddfromdata(cmbType, "select code+' '+name from doctypes where subtype='OC' And Code = '" + gType + "' and branch='" + gBranch + "' and left(code,1)<>'%'", "")
    cmbType.Enabled = False
    txtboxtextblank Me
    txtDocDate.getdate Date
    gridsetting
    mprefix = "        "
    If UCase(gEntrymode) = "DELETE" Then cmdSave.Caption = "Delete"
    If cmbType.ListCount > 0 Then cmbType.ListIndex = 0
    If UCase(gEntrymode) <> "ADD" Then GetDataEdit
End Sub

Private Sub Grid_DblClick()
    Dim mLockrate As String
    mRow = Grid.RowSel
    mCol = Grid.ColSel
    If mCol = 10 Or mCol = 11 Then
        mLockrate = FindValue("Select LockRate From DocTypes Where Code = '" + gType + "' And Branch = '" + gBranch + "'")
        If mLockrate = "False" Then
            With Grid
                .Row = mRow: .Col = mCol
                txtValue.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
                txtValue.text = .TextMatrix(mRow, mCol)
                txtValue.Visible = True
                txtValue.SetFocus
            End With
        End If
    End If
    'QtyCalc
End Sub

'Private Sub txtbatch_Lostfocus()
'    Dim mBatch As String, mSno As String
'    Dim mBatchQty As Currency
'    Dim mBatchQty2 As Currency
'    If txtbatch.text <> "" Then
'        mBatch = Mid(Trim(txtbatch.text), 2, Len(Trim(txtbatch.text)))
'        Dim rsBatch As New ADODB.Recordset
'        'mBatchQty = Val(FindValue("select sum(qty) from stock where code='" + mItemCode + "' and Batch='" + mBatch + "' and Store='" + mStore + "' And NotInStock=0 and WoNumber='" + mWONumber + "'"))
'        'mBatchQty2 = Val(FindValue("select sum(qty2) from stock where code='" + mItemCode + "' and Batch='" + mBatch + "' and Store='" + mStore + "' And NotInStock=0 and WoNumber='" + mWONumber + "'"))
'        mBatchQty = Val(FindValue("select sum(qty) from stock where Batch='" + mBatch + "' and Store='" + mStore + "' And NotInStock=0 and WoNumber = '" + mWONumber + "'"))
'        mBatchQty2 = Val(FindValue("select sum(qty2) from stock where Batch='" + mBatch + "' and Store='" + mStore + "' And NotInStock=0 and WoNumber = '" + mWONumber + "'"))
'    If mBatchQty > 0 Then
'        For i = 0 To Grid.Rows - 1
'            If Grid.TextMatrix(i, 2) = mBatch Then
'                MsgBox "Dear " + gUser + ", This batch already selected in this challan", vbOKOnly + vbInformation
'                Exit Sub
'            End If
'        Next
'
'        'OpenRsView rsBatch, "", "", "select Batch,ExpDate,MfgDate from stock where code='" + mItemCode + "' and Batch='" + mBatch + "' and Qty>0 and Store='" + mStore + "'"
'        OpenRsView rsBatch, "", "", "select Batch,ExpDate,MfgDate,Wonumber from stock where Batch='" + mBatch + "' and Qty>0 and Store='" + mStore + "'"
'        If rsBatch.EOF = False Then
'            With Grid
'                .Rows = .Rows + 1
'                mRow = .Rows - 2
'                mSno = FindSno(mRow - 1)
'                .TextMatrix(mRow, 1) = mSno
'                .TextMatrix(mRow, 2) = mBatch
'                .TextMatrix(mRow, 3) = mBatchQty
'                .TextMatrix(mRow, 4) = mBatchQty2
'                .TextMatrix(mRow, 5) = rsBatch!ExpDate
'                .TextMatrix(mRow, 6) = rsBatch!mfgdate
'                Dim mOA As String
'                mOA = FindValue("Select Distinct WoParent From WorkOrder Where Yearcode+Type+Prefix+srl = '" + rsBatch!Wonumber + "'")
'                .TextMatrix(mRow, 9) = mOA
'            End With
'        End If
'        rsBatch.Close
'    End If
'    End If
'    txtbatch.text = ""
'    QtyCalc
'End Sub

Private Sub TxtBatch_DblClick()
    With frmpickdata
         txtbatch.text = ""
         Dim mtb As String
         
         ' add on 29-01-2014 for sales challan temp table by pankaj
         mtb = FindValue("select Name from Sysobjects where name='OC'")
         If mtb = "" Then
            CnnDatabase.Execute "select  * into oc from (select Batch,sum(qty) as Qty,sum(qty2) as Qty2,Code from stock where branch='" + gBranch + "' and store='" + mStore + "' and code in (" + mWoCOde + ") and notinstock=0 group by batch,code,branch,store having sum(qty)>0) as a"
         Else
            CnnDatabase.Execute "delete from OC"
            msqlstr = "Insert into OC select Batch,sum(qty) as Qty,sum(qty2) as Qty2,Code from stock where branch='" + gBranch + "' and store='" + mStore + "' and code in (" + mWoCOde + ") and notinstock=0 group by batch,code,branch,store having sum(qty)>0"
            CnnDatabase.Execute msqlstr
         End If

        .Tag = "Batch"
        '.mRespStr = "Select Batch,Sum(Qty) as Qty,Mfgdate,ExpDate as Qty from Stock where Code='" + mItemCode + "' And NotinStock=0 and Store='" + mStore + "' And WONumber in (" + mWONumber + ") Group By Batch,ExpDate,MfgDate Having(Sum(Qty))>0 Order by Batch"
        '.mRepStr = "Select Batch,Sum(Qty) as Qty,Sum(Qty2) as Qty2 from Stock where NotinStock=0 and Store='" + mStore + "' And WONumber in (" + mWONumber + ") And Code in (" + mWoCOde + ") And Batch not in (Select Distinct Batch From Stock Where SubType ='OC' and Batch <>'') Group By Batch  Having(Sum(Qty))>0 Order by Batch"

' change on 5-12-13 for existing batch not show by pankaj
'        .mRepStr = "Select Stock.Batch,Sum(stock.Qty) as Qty, Sum(Stock.Qty2) as Qty2,Stock.Code as P_Code from Stock" _
'                    & " where Stock.Branch = '" + gBranch + "' And stock.NotinStock=0 and stock.Store='" + mStore + "' And stock.WONumber in (" + mWONumber + ") and branch='" + gBranch + "' And " _
'                    & " stock.Code in (" + mWoCOde + ") Group By stock.Batch,Stock.Code " _
'                    & " Having Sum(Stock.Qty)-(Select Isnull(Sum(Abs(Qty)),0) From Stock S Where Branch='" + gBranch + "' and Subtype in ('OC') And Batch = stock.Batch)>0  Order by stock.Batch"
        
'        .mRepStr = "select Batch,sum(qty)-isnull((select abs(sum(qty)) from stock s where branch=stock.branch and store=stock.store and batch=stock.batch and subtype='OC'),0) as Qty," _
'            & " sum(qty2)-isnull((select abs(sum(qty2)) from stock s where branch=stock.branch and store=stock.store and batch=stock.batch and subtype='OC'),0) as Qty2," _
'            & " Code from stock where branch='" + gBranch + "' and store='" + mStore + "' and wonumber in (" + mWONumber + ") and code in (" + mWoCOde + ") and qty>0" _
'            & " group by batch,code,branch,store" _
'            & " having sum(qty)-isnull((select abs(sum(qty)) from stock s where branch=stock.branch and store=stock.store and batch=stock.batch and subtype='OC'),0)>0 Order by Batch"

        .mRepStr = "select Batch,sum(qty) as Qty,sum(qty2) as Qty2,Code from stock where batch in (select batch from oc) and branch='" + gBranch + "' and code in (" + mWoCOde + ") and store='" + mStore + "' and notinstock=0 and wonumber in (" + mWONumber + ") group by batch,code"
        
        .mMultiSelect = True
        frmpickdata.cmdSelectAll.Visible = True
        .Show vbModal
        mCurrName = ""
        mCurrRate = 0
                    
        If .Tag <> "" Then
            Dim rsBatch As New ADODB.Recordset
            Dim mSno As String
            'OpenRsView rsBatch, "", "", "Select Code,batch,sum(qty) as Qty,Sum(Qty2) as Qty2, MfgDate,ExpDate,Sum(wt) as wt From Stock where code='" + mItemCode + "' and Store='" + mStore + "' and Batch in (" + .Tag + ")  and notinstock = 0 and Left(Authorise,1) = 'A' Group By Batch,ExpDate,MfgDate,code Order By Batch"
            OpenRsView rsBatch, "", "", "Select Code,Batch,Sum(Qty) as Qty,Sum(Qty2) as Qty2,Avg(Wt) as wt,xthickness,xwidth,xcolor,xlength,xgrade,xguage from Stock where branch='" + gBranch + "' and Code in (" + mWoCOde + ") And NotinStock=0 and Store='" + mStore + "' and Batch in (" + .Tag + ") And WONumber in (" + mWONumber + ") Group By Code,Batch,xthickness,xwidth,xcolor,xlength,xgrade,xguage  Having(Sum(Qty))<>0 Order by Code,Batch"
            'OpenRsView rsBatch, "", "", "Select Stock.code,stock.Batch,Sum(stock.Qty)-abs(s.qty) as Qty,Sum(stock.Qty2)-abs(isnull(s.qty2,0)) as Qty2,Avg(stock.Wt) as wt from Stock left outer join stock s on stock.batch=s.batch and s.subtype='OC' and stock.code=s.code where stock.NotinStock=0 and stock.Store='" + mStore + "' and stock.Batch in (" + .Tag + ") And stock.WONumber in (" + mWONumber + ") And stock.Code in (" + mWoCOde + ") Group By stock.Batch,s.qty,s.qty2,stock.code Having(Sum(stock.Qty)-abs(isnull(s.qty,0)))>0  Order by stock.Batch"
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
                 
                    mExpDate = FindValue("Select Top 1 ExpDate From Stock Where branch='" + gBranch + "' and Batch = '" + rsBatch!Batch + "' and Store = '" + mStore + "' and Wonumber<>'' Order By ExpDate Desc")
                    mMfgDate = FindValue("Select Top 1 MFGDate From Stock Where branch='" + gBranch + "' and Batch = '" + rsBatch!Batch + "' and Store = '" + mStore + "' and Wonumber<>'' Order By ExpDate Desc")
                    Grid.TextMatrix(mRow, 7) = mExpDate
                    Grid.TextMatrix(mRow, 8) = mMfgDate
                    mWO = FindValue("Select Distinct Wonumber From Stock Where branch='" + gBranch + "' and Batch = '" + rsBatch!Batch + "' and Store = '" + mStore + "' and Wonumber<>''")
                    mOA = FindValue("Select Distinct WoParent From WorkOrder Where branch='" + gBranch + "' and Yearcode+Type+Prefix+srl = '" + mWO + "' and WoParent<>''")
                    Grid.TextMatrix(mRow, 9) = mOA
                    
                    'Add by pankaj on 14-Aug-2013 for Multy Curr. challan
                    mCRate = 0
                    mRate = 0
                    
                    mRateon = FindValue("Select IsNull(Rateon,0) From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mCurrName = FindValue("Select IsNull(CurrName,'') From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mCurrRate = FindValue("Select IsNull(CurrRate,0) From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mCRate = FindValue("Select IsNull(CRate,0) From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mRate = FindValue("Select IsNull(Rate,0) From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")

                    mPerUnit = FindValue("Select PerUnit From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mDiscPer = FindValue("Select IsNull(Disc,0) From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mTaxCode = FindValue("Select TaxCode From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mDiscAmt = FindValue("Select IsNull(DiscAmt,0) From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mSalesMan = FindValue("Select SalesMan From Orders Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) And Prefix = substring('" + mOA + "',15,8) And Srl = Right('" + mOA + "',6)")
                    mUnit = FindValue("Select Unit From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    mUnit2 = FindValue("Select Unit2 From Ordersstk Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) ANd Prefix = substring('" + mOA + "',15,8) And Sno = substring('" + mOA + "',23,5) And Srl = Right('" + mOA + "',6)")
                    
                    ' add by pankaj on 2-3-13 for pick Address Detials from sales order
                    mAltAdd = ""
                    mDelyAdd = ""
                    mAltAdd = FindValue("Select AltAddress From Orders Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) And Prefix = substring('" + mOA + "',15,8) And Srl = Right('" + mOA + "',6)")
                    mDelyAdd = FindValue("Select DelyAltAdd From Orders Where branch='" + gBranch + "' and Yearcode = Left('" + mOA + "',11) And Type = substring('" + mOA + "',12,3) And Prefix = substring('" + mOA + "',15,8) And Srl = Right('" + mOA + "',6)")
                    
                    
                    'for amt cal in grid 1-9-12
                    mNetAmt = 0
                    If mRateon = "0" Then
                        If UCase(mCurrName) <> "INR" Then
                            mNetAmt = rsBatch!Qty * mCRate
                        Else
                            mNetAmt = rsBatch!Qty * mRate
                        End If
                    Else
                        If UCase(mCurrName) <> "INR" Then
                            mNetAmt = rsBatch!Qty2 * mCRate
                        Else
                            mNetAmt = rsBatch!Qty2 * mRate
                        End If
                    End If
                    
                    
                    Grid.TextMatrix(mRow, 10) = ""
                    If UCase(mCurrName) <> "INR" Then
                        Grid.TextMatrix(mRow, 11) = mCRate
                    Else
                        Grid.TextMatrix(mRow, 11) = mRate
                    End If
                    Grid.TextMatrix(mRow, 12) = mDiscAmt
                    Grid.TextMatrix(mRow, 13) = mDiscPer
                    Grid.TextMatrix(mRow, 14) = mPerUnit
                    Grid.TextMatrix(mRow, 15) = mTaxCode
                    Grid.TextMatrix(mRow, 16) = mUnit
                    Grid.TextMatrix(mRow, 17) = mUnit2
                    Grid.TextMatrix(mRow, 18) = mNetAmt
                    'add by pankaj 30-11-2013 for allocation
                    Grid.TextMatrix(mRow, 19) = rsBatch!Xthickness
                    Grid.TextMatrix(mRow, 20) = rsBatch!xWidth
                    Grid.TextMatrix(mRow, 21) = rsBatch!xcolor
                    Grid.TextMatrix(mRow, 22) = rsBatch!xLength
                    Grid.TextMatrix(mRow, 23) = rsBatch!xGrade
                    Grid.TextMatrix(mRow, 24) = rsBatch!xguage
                    
                    rsBatch.MoveNext
                Loop
            End If
            rsBatch.Close
        End If
    End With
    Unload frmpickdata
    If Me.Tag <> "" Then
        Grid.Rows = Grid.Rows + 1
    Else
        Grid.Rows = Grid.Rows
    End If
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
        .Cols = 25
        .TextMatrix(0, 1) = "Sno."
        .TextMatrix(0, 2) = "Code"
        .TextMatrix(0, 3) = "Batch No."
        .TextMatrix(0, 4) = "Qty."
        'add by ritesh on 14-Jul-2011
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
        .TextMatrix(0, 18) = "Amt"
        .TextMatrix(0, 19) = "Thickness"
        .TextMatrix(0, 20) = "Width"
        .TextMatrix(0, 21) = "Color"
        .TextMatrix(0, 22) = "Length"
        .TextMatrix(0, 23) = "Grade"
        .TextMatrix(0, 24) = "Guage"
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
        .ColWidth(18) = 2000
        .ColWidth(19) = 1000
        .ColWidth(20) = 1000
        .ColWidth(21) = 1000
        .ColWidth(22) = 1000
        .ColWidth(23) = 1000
        .ColWidth(24) = 1000
        
        .FixedRows = 1
    End With
End Function

Private Function QtyCalc()
    mQty = 0
    mqty2 = 0
    mTotAmt = 0
    For i = 1 To Grid.Rows - 1
        mQty = mQty + Val(Grid.TextMatrix(i, 4))
        mqty2 = mqty2 + Val(Grid.TextMatrix(i, 6))
        mTotAmt = mTotAmt + Val(Grid.TextMatrix(i, 18))
    Next
    txtchlnqty.text = mQty
    txtChlnQty2.text = mqty2
    txtamt.text = mTotAmt
End Function

Private Sub txtDocDate_nextsetfocus()
    txtDocDate.GetmDate
    If CheckPeriodLock(gType, Format(txtDocDate.mDate, "dd-mmm-yyyy")) = True Then
        txtDocDate.datesetfocus
        cmbParty.Enabled = False
        TxtOrdNumber.Enabled = False
        Exit Sub
    End If
    If Format(txtDocDate.mDate, "dd-mmm-yyyy") < Format(Now, "dd-mmm-yyyy") Then
        If CheckBackDateLock(gType, Format(txtDocDate.mDate, "dd-mmm-yyyy")) = True Then
            txtDocDate.datesetfocus
            cmbParty.Enabled = False
            cmdSave.Enabled = False
            TxtOrdNumber.Enabled = False
            Exit Sub
        End If
    End If
    cmbParty.Enabled = True
    TxtOrdNumber.Enabled = True
    cmdSave.Enabled = True
End Sub

Private Sub TxtOrdNumber_DblClick()
    mPartyCode = FindValue("select code from Master where name='" + cmbParty.text + "' and Flag='L'")
    For i = 0 To ListParty.ListCount - 1
        If ListParty.Selected(i) = True Then
            ListParty.ListIndex = i
            mCode = FindValue("Select Code From Master Where Name =  '" + ListParty.text + "'")
            mName = mName + mCode
        End If
    Next
    
    mName = mName + mPartyCode
    
    If mName = "" Then Exit Sub
    cmbParty.Enabled = False
    With frmpickdata
        .mRepCode = "PICKDATA - ORDER"
        .mRepStr = " from OrdersStk as a" & _
            " inner join itemmaster on itemmaster.code=a.code" & _
            " where A.Branch = '" + gBranch + "' And Charindex(a.Party,'" + mName + "')<>0 and a.subtype='OS' and a.Pending>0 " & _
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
            
            mWoCOde = ""
            mWONumber = ""
            'OpenRsView rsFind, "WorkOrder", "WOParent='" + TxtOrdNumber.text + "'", , "WOParent,YearCode,Type,Prefix,Srl"
            OpenRsView rsFind, "WorkOrder", "WOParent in (" + mOrdNumber + ") And Branch ='" + gBranch + "'", , "Code,WOParent,YearCode,Type,Prefix,Srl"
            If rsFind.EOF = False Then
                rsFind.MoveFirst
                Do While rsFind.EOF = False
                    mWoCOde = mWoCOde + "'" + rsFind!Code + "',"
                    mWONumber = mWONumber + "'" + rsFind!Yearcode + rsFind!Type + rsFind!Prefix + rsFind!srl + "',"
                    rsFind.MoveNext
                Loop
                If mWONumber <> "" Then mWONumber = Mid(mWONumber, 1, Len(mWONumber) - 1)
                If mWoCOde <> "" Then mWoCOde = Mid(mWoCOde, 1, Len(mWoCOde) - 1)
            End If
            rsFind.Close
            
            LblCurrName.Caption = FindValue("Select Distinct CurrName from Ordersstk where Branch='" + gBranch + "' and yearcode+type+prefix+sno+srl in (" + mOrdNumber + ")")
            LblCurrRate.Caption = FindValue("Select Distinct CurrRate from Ordersstk where Branch='" + gBranch + "' and yearcode+type+prefix+sno+srl in (" + mOrdNumber + ")")
            
        End If
    End With
    Unload frmpickdata
    cmdSave.Enabled = True
End Sub
Private Sub TxtOrdNumber_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub GetDataEdit()
    Dim rsData As New ADODB.Recordset
    Dim nPrt As String
    OpenRsView rsData, "Stock", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "' order by Sno"
    If rsData.EOF = False Then
        Grid.Rows = 1
        rsData.MoveFirst
        ComboDataSelect cmbType, FindValue("select IsNull(Code+' '+Name,'') from DocTypes where Code='" + gType + "' and Branch='" + gBranch + "'")
        ComboDataSelect cmbParty, FindValue("Select IsNull(Name,'') from Master where Code='" + rsData!Party + "'")
        
        'add by pankaj for Address detials at Edittime on date 15-4-13
        
        nPrt = FindValue("Select Code From Master Where Name = '" + cmbParty.text + "'")
        Call comboboxaddfromdata(CmbAltAdd, "Select Cast(SNo as Varchar) +', '+ isnull(Adrl1,'') +', '+ Isnull(Adrl2,'')+', '+Isnull(Areamaster.Name,'') from Address Left outer join areamaster on Address.Area = Areamaster.code Where Address.Code = '" + nPrt + "' ", "")
        Call comboboxaddfromdata(CmbDelyAdd, "Select Cast(SNo as Varchar) +', '+ isnull(Adrl1,'') +', '+ Isnull(Adrl2,'')+', '+Isnull(Areamaster.Name,'') from Address Left outer join areamaster on Address.Area = Areamaster.code Where Address.Code = '" + nPrt + "' ", "")
        
        Dim mAlt As String, mDely As String, nAlt As String, nDely As String
        mAlt = FindValue("select AltAddress from sales where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'")
        mDely = FindValue("select Delyaltadd from sales where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'")
        
        nAlt = FindValue("Select Cast(SNo as Varchar) +', '+ isnull(Adrl1,'') +', '+ Isnull(Adrl2,'')+', '+Isnull(Areamaster.Name,'') from Address Left outer join areamaster on Address.Area = Areamaster.code Where Address.Code = '" + nPrt + "'  and sno='" + mAlt + "'")
        nDely = FindValue("Select Cast(SNo as Varchar) +', '+ isnull(Adrl1,'') +', '+ Isnull(Adrl2,'')+', '+Isnull(Areamaster.Name,'') from Address Left outer join areamaster on Address.Area = Areamaster.code Where Address.Code = '" + nPrt + "'  and sno='" + mDely + "'")
        
        CmbAltAdd.text = nAlt
        CmbDelyAdd.text = nDely
                
        cmbParty.Enabled = False
        cmbType.Enabled = False
        txtsrl.text = rsData!srl
        txtDocDate.getdate rsData!Docdate
        mtype = rsData!Type
        mprefix = rsData!Prefix
        msrl = rsData!srl
        LblCurrName.Caption = rsData!CurrName
        LblCurrRate.Caption = rsData!CurrRate
        mCurrName = rsData!CurrName
        mCurrRate = rsData!CurrRate
        mCRate = rsData!CRate
        nOrd = ""
        nOrd = rsData!OrdNumber
        
        Dim aa As String
        aa = rsData!Xthickness
        
        QtyCalc
        Do While rsData.EOF = False
            If InStr(TxtOrdNumber.text, rsData!OrdNumber) = 0 Then
                TxtOrdNumber.text = TxtOrdNumber.text + "'" + rsData!OrdNumber + "'" + ","
            End If
            'If TxtOrdNumber.text <> "" Then TxtOrdNumber.text = Mid(TxtOrdNumber.text, 1, Len(TxtOrdNumber.text) - 1)
            mRateon = rsData!rATEON
            Grid.AddItem "" + vbTab _
                & CStr(rsData!sno) + vbTab _
                & rsData!Code + vbTab _
                & rsData!Batch + vbTab _
                & CStr(Abs(rsData!Qty)) + vbTab _
                & CStr(rsData!wt) + vbTab _
                & CStr(Abs(rsData!Qty2)) + vbTab _
                & Format(rsData!ExpDate, "DD/MM/YYYY") + vbTab _
                & Format(rsData!mfgdate, "DD/MM/YYYY") + vbTab _
                & rsData!OrdNumber + vbTab _
                & rsData!Narr + vbTab _
                & IIf(UCase(mCurrName) <> "INR", CStr(rsData!CRate), CStr(rsData!Rate)) + vbTab _
                & CStr(rsData!DiscAmt) + vbTab _
                & CStr(rsData!Disc) + vbTab _
                & rsData!PerUnit + vbTab _
                & rsData!TaxCode + vbTab _
                & "" + vbTab _
                & "" + vbTab _
                & CStr(IIf(mRateon = "0", IIf(UCase(mCurrName) <> "INR", Abs(rsData!Qty) * rsData!CRate, Abs(rsData!Qty) * rsData!Rate), IIf(UCase(mCurrName) <> "INR", Abs(rsData!Qty2) * rsData!CRate, Abs(rsData!Qty2) * rsData!Rate))) + vbTab _
                & rsData!Xthickness + vbTab _
                & rsData!xWidth + vbTab _
                & rsData!xcolor + vbTab _
                & rsData!xLength + vbTab _
                & rsData!xGrade + vbTab _
                & rsData!xguage
            rsData.MoveNext
        Loop
    End If
    rsData.Close
    If TxtOrdNumber.text <> "" Then TxtOrdNumber.text = Mid(TxtOrdNumber.text, 1, Len(TxtOrdNumber.text) - 1)
    mOrdNumber = TxtOrdNumber.text
    CnnDatabase.Execute "Insert into " + mTempItemAddon + " Select * From Addon@D where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And Type='" + gType + "' And Prefix='" + gPrefix + "' And Srl='" + gSrl + "'"
    
    If gEntrymode = "Delete" Then
        cmdSave.Caption = "Delete"
        Grid.Enabled = False
    End If
    
    If FindValue("Select IsNull(Type+Srl,'') from Stock where Branch='" + gBranch + "' and Left(ChlnNumber,22)='" + gYearcode + gType + gPrefix + "' and SubString(ChlnNumber,28,6)='" + gSrl + "'") <> "" Then
        cmdSave.Caption = "View"
        cmdSave.Enabled = False
        lblentrymode.Caption = "View/Print Mode"
        cmdprodadd.Enabled = False
        cmdproddelete.Enabled = False
        cmdProdEdit.Enabled = False
        Grid.Enabled = True
    End If
    QtyCalc
End Sub
Private Sub DeleteTransaction()
    With CnnDatabase
        .BeginTrans
        Dim m1 As New ADODB.Recordset
        Dim mUpdate As New ADODB.Recordset
        Dim mOA As String
        mOA = TxtOrdNumber.text
        OpenRsChange mUpdate, "Stock", "OrdNumber in (" + mOA + ") and SubType = '" + gSubtype + "' and Srl='" + msrl + "' Group By OrdNumber ", "", "Sum(Abs(Qty)) as Qty,OrdNumber"
        If mUpdate.EOF = False Then
          mUpdate.MoveFirst
          Do While mUpdate.EOF <> True
                Dim Oqty As String
                Oqty = Val(mUpdate!Qty)
                CnnDatabase.Execute "Update OrdersStk Set Pending = Pending + " + Oqty + " Where Yearcode+Type+PRefix+Sno+srl = '" + mUpdate!OrdNumber + "'"
                mUpdate.MoveNext
          Loop
        End If
        mUpdate.Close
        .Execute "Delete from Sales where YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        .Execute "Delete From Stock Where Yearcode = '" + gYearcode + "' and Branch = '" + gBranch + "' and Type = '" + gType + "' and Prefix = '" + gPrefix + "' and Srl ='" + gSrl + "' "
        .Execute "Delete From StockExcise Where Yearcode = '" + gYearcode + "' and Branch = '" + gBranch + "' and Type = '" + gType + "' and Prefix = '" + gPrefix + "' and Srl ='" + gSrl + "' "
        .Execute "Delete From AddonOC Where Yearcode ='" + gYearcode + "' and Branch = '" + gBranch + "' And Type = '" + gType + "' And Prefix = '" + gPrefix + "' And Srl = '" + gSrl + "'"
        .Execute "Delete From Addon@D Where Yearcode = '" + gYearcode + "' And branch ='" + gBranch + "' and Type ='" + gType + "' And Prefix = '" + gPrefix + "' And Srl = '" + gSrl + "'"
        .CommitTrans
    End With
    cmdexit_Click
End Sub

Private Sub txtValue_Change()
      Grid.TextMatrix(mRow, mCol) = txtValue.text
End Sub
Private Sub txtValue_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtValue_LostFocus
        txtValue.Visible = False
        Grid.SetFocus
        'QtyCalc
    End If
End Sub

Private Sub txtValue_LostFocus()
    If mRateon = "0" Then
        Grid.TextMatrix(mRow, 18) = Grid.TextMatrix(mRow, 4) * Grid.TextMatrix(mRow, 11)
    Else
        Grid.TextMatrix(mRow, 18) = Grid.TextMatrix(mRow, 6) * Grid.TextMatrix(mRow, 11)
    End If
    QtyCalc
End Sub
